import {
  ADO_CONFIG_KEY,
  loadAdoConfig,
  validateAdoConfig,
} from "./ado-config.mjs";
import {
  attachPullRequestBlockingReasons,
  attachPullRequestConflictInfo,
  attachPullRequestLastCommitTimes,
  attachWaitingForAuthorImUsernames,
  fetchConnectionIdentity,
  filterMyPullRequests,
  filterPullRequestsForExtension,
  getExtensionReviewerContext,
  listActivePullRequestsByCreator,
  listActivePullRequestsForAllowedReviewers,
  listCompletedPullRequestsByCreator,
  listPullRequestImReminders,
  logAdoError,
  mapPullRequestToItem,
  MY_TAB_CREATOR_OVERRIDE_ID,
  resolveConfiguredGroupMemberIds,
  setReviewerVoteApprove,
  sortMyPullRequestsNewestFirst,
  sortPullRequestsOldestFirst,
} from "./ado-api.mjs";
import {
  HEXA_UI_CONTRIBUTE_WEB_URL,
} from "./im-chat.mjs";
import {
  BADGE_STYLES,
  countWaitingPullRequests,
  getToolbarBadgeStyleKey,
} from "./working-time.mjs";

const ALARM_NAME = "refresh-pull-requests";
const CHECK_INTERVAL_MINUTES = 10;
const REFRESH_MESSAGE_TYPE = "manual-refresh";
const SYNC_BADGE_MESSAGE_TYPE = "sync-badge";
const APPROVE_MESSAGE_TYPE = "approve-pull-request";
const LOAD_MY_COMPLETED_MESSAGE_TYPE = "load-my-completed-pull-requests";
const LOAD_PR_IM_REMINDERS_MESSAGE_TYPE = "load-pr-im-reminders";
const FILL_IM_CONTRIBUTE_MESSAGE_TYPE = "fill-im-contribute-draft";
const MY_COMPLETED_PAGE_SIZE = 10;
const STORAGE_KEY = "prState";
const UPDATE_STATE_KEY = "prUpdateState";
const GITHUB_MANIFEST_URL = "https://raw.githubusercontent.com/konstantin-kuzin/pr-notify/main/manifest.json";
const APPROVE_REFRESH_TIMEOUT_MS = 15_000;
const APPROVE_REFRESH_INTERVAL_MS = 2_000;
const IM_COMPOSER_READY_TIMEOUT_MS = 90_000;
const IM_COMPOSER_POLL_MS = 400;
const IM_COMPOSER_SETTLE_MS = 500;

const DEFAULT_STATE = {
  items: [],
  count: 0,
  waitingForAuthorItems: [],
  approvedItems: [],
  myItems: [],
  myCount: 0,
  lastCheckedAt: null,
  lastSuccessAt: null,
  lastTrigger: null,
  lastError: null,
  previousItemIds: [],
};

chrome.runtime.onInstalled.addListener(() => {
  void bootstrap({ refresh: true, trigger: "install" });
});

chrome.runtime.onStartup.addListener(() => {
  void bootstrap({ refresh: true, trigger: "startup" });
});

chrome.alarms.onAlarm.addListener((alarm) => {
  if (alarm.name !== ALARM_NAME) {
    return;
  }

  void restoreBadgeFromState().then(() => refreshPullRequests("alarm"));
});

chrome.storage.onChanged.addListener((changes, areaName) => {
  if (areaName !== "local") {
    return;
  }

  if (changes[ADO_CONFIG_KEY]) {
    void refreshPullRequests("config-change");
  }

  if (changes[STORAGE_KEY]) {
    void restoreBadgeFromState();
  }
});

chrome.runtime.onMessage.addListener((message, _sender, sendResponse) => {
  if (message?.type === SYNC_BADGE_MESSAGE_TYPE) {
    void restoreBadgeFromState()
      .then(() => {
        sendResponse({ ok: true });
      })
      .catch((error) => {
        sendResponse({
          ok: false,
          error: error instanceof Error ? error.message : String(error),
        });
      });

    return true;
  }

  if (message?.type === REFRESH_MESSAGE_TYPE) {
    void restoreBadgeFromState();

    void refreshPullRequests("manual")
      .then((state) => {
        sendResponse({ ok: true, state });
      })
      .catch((error) => {
        sendResponse({
          ok: false,
          error: error instanceof Error ? error.message : String(error),
        });
      });

    return true;
  }

  if (message?.type === APPROVE_MESSAGE_TYPE) {
    void approvePullRequest(message?.pullRequestId)
      .then((result) => {
        sendResponse({ ok: true, result });
      })
      .catch((error) => {
        sendResponse({
          ok: false,
          error: error instanceof Error ? error.message : String(error),
        });
      });

    return true;
  }

  if (message?.type === LOAD_MY_COMPLETED_MESSAGE_TYPE) {
    void loadMyCompletedPullRequests({
      skip: message?.skip,
      top: message?.top,
    })
      .then((result) => {
        sendResponse({ ok: true, ...result });
      })
      .catch((error) => {
        sendResponse({
          ok: false,
          error: error instanceof Error ? error.message : String(error),
        });
      });

    return true;
  }

  if (message?.type === LOAD_PR_IM_REMINDERS_MESSAGE_TYPE) {
    void loadPullRequestImReminders(message?.pullRequestId, message?.creatorId)
      .then((payload) => {
        sendResponse({ ok: true, ...payload });
      })
      .catch((error) => {
        sendResponse({
          ok: false,
          error: error instanceof Error ? error.message : String(error),
        });
      });

    return true;
  }

  if (message?.type === FILL_IM_CONTRIBUTE_MESSAGE_TYPE) {
    void fillImContributeComposer(message?.text, message?.html)
      .then((inserted) => {
        sendResponse({ ok: true, inserted });
      })
      .catch((error) => {
        sendResponse({
          ok: false,
          error: error instanceof Error ? error.message : String(error),
        });
      });

    return true;
  }

  return undefined;
});

void bootstrap({ refresh: false, trigger: "service-worker-load" });

async function restoreBadgeFromState() {
  const state = await getStoredState();
  const count = state.lastError ? 0 : countWaitingPullRequests(state.items);

  if (state.count !== count) {
    await saveState({ ...state, count });
  }

  await updateBadge(count, {
    isError: !!state.lastError,
    items: state.items,
    checkedAt: state.lastCheckedAt,
  });
}

async function bootstrap({ refresh, trigger }) {
  await ensureAlarm();
  void checkForUpdates();
  await restoreBadgeFromState();

  const state = await getStoredState();

  if (refresh || !state.lastSuccessAt) {
    await refreshPullRequests(trigger);
  }
}

async function ensureAlarm() {
  const alarm = await chrome.alarms.get(ALARM_NAME);

  if (alarm) {
    return;
  }

  await chrome.alarms.create(ALARM_NAME, {
    periodInMinutes: CHECK_INTERVAL_MINUTES,
  });
}

async function refreshPullRequests(trigger) {
  const previousState = await getStoredState();
  const checkedAt = new Date().toISOString();
  const config = await loadAdoConfig();
  const validationErrors = validateAdoConfig(config);

  if (validationErrors.length > 0) {
    const nextState = {
      ...previousState,
      count: 0,
      lastCheckedAt: checkedAt,
      lastTrigger: trigger,
      lastError: `${validationErrors.join(" ")} Откройте настройки расширения.`,
    };

    logAdoError("config", new Error(nextState.lastError));
    await updateBadge(0, { isError: true });
    await saveState(nextState);
    return nextState;
  }

  try {
    const identity = await fetchConnectionIdentity(config);
    // TEMP: вкладка My показывает PR тестового пользователя, не текущего.
    const myCreatorId = MY_TAB_CREATOR_OVERRIDE_ID || identity.id;
    const { allowedReviewerIds } = getExtensionReviewerContext(config, identity.id);
    const [rawPullRequests, rawMyPullRequests] = await Promise.all([
      listActivePullRequestsForAllowedReviewers(config, allowedReviewerIds),
      listActivePullRequestsByCreator(config, myCreatorId),
    ]);
    const { filtered, waitingForAuthor, approved } = await filterPullRequestsForExtension(
      config,
      rawPullRequests,
      identity.id,
    );
    const myFiltered = filterMyPullRequests(rawMyPullRequests);
    const groupMemberIds = await resolveConfiguredGroupMemberIds(config);
    const [enrichedPullRequests, enrichedWaitingForAuthor] = await Promise.all([
      attachPullRequestLastCommitTimes(config, filtered, groupMemberIds),
      attachPullRequestLastCommitTimes(config, waitingForAuthor, groupMemberIds, {
        captureWaitingForAuthorVote: true,
        currentUserId: identity.id,
      }),
    ]);
    const [reviewWithReasons, myWithReasons] = await Promise.all([
      attachPullRequestBlockingReasons(config, enrichedPullRequests),
      attachPullRequestBlockingReasons(config, myFiltered),
    ]);
    const [reviewWithConflicts, myWithConflicts] = await Promise.all([
      attachPullRequestConflictInfo(config, reviewWithReasons),
      attachPullRequestConflictInfo(config, myWithReasons),
    ]);

    const items = sortPullRequestsOldestFirst(
      reviewWithConflicts
        .map((pr) => mapPullRequestToItem(pr, config))
        .filter(Boolean),
    );
    const waitingForAuthorItems = sortPullRequestsOldestFirst(
      enrichedWaitingForAuthor
        .map((pr) => mapPullRequestToItem(pr, config))
        .filter(Boolean),
    );
    const approvedItems = sortMyPullRequestsNewestFirst(
      approved
        .map((pr) => mapPullRequestToItem(pr, config))
        .filter(Boolean),
    );
    const myItems = sortMyPullRequestsNewestFirst(
      myWithConflicts
        .map((pr) => mapPullRequestToItem(pr, config))
        .filter(Boolean),
    );

    try {
      await attachWaitingForAuthorImUsernames(config, [
        ...items,
        ...waitingForAuthorItems,
        ...approvedItems,
        ...myItems,
      ]);
    } catch (error) {
      logAdoError("attachWaitingForAuthorImUsernames", error);
    }

    const nextState = {
      items,
      count: countWaitingPullRequests(items),
      waitingForAuthorItems,
      approvedItems,
      myItems,
      myCount: myItems.length,
      lastCheckedAt: checkedAt,
      lastSuccessAt: checkedAt,
      lastTrigger: trigger,
      lastError: null,
      previousItemIds: items.map((item) => item.id),
    };

    await saveState(nextState);
    await updateBadge(nextState.count, {
      items: nextState.items,
      checkedAt: nextState.lastCheckedAt,
    });

    const newItems = items.filter(
      (item) => !previousState.previousItemIds?.includes(item.id),
    );

    if (newItems.length > 0) {
      void showNotification(newItems);
    }

    return nextState;
  } catch (error) {
    logAdoError("refreshPullRequests", error);
    const nextState = {
      ...previousState,
      count: 0,
      lastCheckedAt: checkedAt,
      lastTrigger: trigger,
      lastError: error instanceof Error ? error.message : String(error),
    };

    await updateBadge(0, { isError: true });
    await saveState(nextState);
    return nextState;
  }
}

async function getStoredState() {
  const stored = await chrome.storage.local.get(STORAGE_KEY);
  return {
    ...DEFAULT_STATE,
    ...(stored[STORAGE_KEY] ?? {}),
  };
}

async function saveState(state) {
  await chrome.storage.local.set({
    [STORAGE_KEY]: state,
  });
}

async function checkForUpdates() {
  const localVersion = chrome.runtime.getManifest().version;
  const checkedAt = new Date().toISOString();
  const abortController = new AbortController();
  const timeoutId = setTimeout(() => abortController.abort(), 3000);

  try {
    const response = await fetch(GITHUB_MANIFEST_URL, {
      cache: "no-store",
      signal: abortController.signal,
    });

    if (!response.ok) {
      throw new Error(`GitHub manifest HTTP ${response.status}`);
    }

    const remoteManifest = await response.json();
    const latestVersion = typeof remoteManifest?.version === "string"
      ? remoteManifest.version.trim()
      : "";

    if (!latestVersion) {
      throw new Error("GitHub manifest does not contain version");
    }

    await chrome.storage.local.set({
      [UPDATE_STATE_KEY]: {
        checkedAt,
        localVersion,
        latestVersion,
        hasUpdate: isRemoteVersionNewer(latestVersion, localVersion),
        error: null,
      },
    });
  } catch (error) {
    await chrome.storage.local.set({
      [UPDATE_STATE_KEY]: {
        checkedAt,
        localVersion,
        latestVersion: "",
        hasUpdate: false,
        error: error instanceof Error ? error.message : String(error),
      },
    });
  } finally {
    clearTimeout(timeoutId);
  }
}

function isRemoteVersionNewer(remoteVersion, localVersion) {
  const remoteParts = parseVersionParts(remoteVersion);
  const localParts = parseVersionParts(localVersion);
  const maxLength = Math.max(remoteParts.length, localParts.length);

  for (let index = 0; index < maxLength; index += 1) {
    const remotePart = remoteParts[index] ?? 0;
    const localPart = localParts[index] ?? 0;

    if (remotePart > localPart) {
      return true;
    }

    if (remotePart < localPart) {
      return false;
    }
  }

  return false;
}

function parseVersionParts(version) {
  return String(version ?? "")
    .split(".")
    .map((part) => Number.parseInt(part, 10))
    .map((part) => (Number.isFinite(part) ? part : 0));
}

const ICON_PATHS = {
  default: {
    16: "icons/icon-16.png",
    32: "icons/icon-32.png",
  },
  green: {
    16: "icons/icon-16-green.png",
    32: "icons/icon-32-green.png",
  },
  orange: {
    16: "icons/icon-16-orange.png",
    32: "icons/icon-32-orange.png",
  },
  red: {
    16: "icons/icon-16-red.png",
    32: "icons/icon-32-red.png",
  },
  error: {
    16: "icons/icon-16-error.png",
    32: "icons/icon-32-error.png",
  },
};

function getIconPathsForBadge(count, items, checkedAt) {
  const key = getToolbarBadgeStyleKey(count, items, checkedAt);
  return ICON_PATHS[key] ?? ICON_PATHS.default;
}

async function updateBadge(count, { isError = false, items = [], checkedAt = null } = {}) {
  if (isError) {
    await chrome.action.setIcon({ path: ICON_PATHS.error });
    await chrome.action.setBadgeText({ text: "" });
    return;
  }

  await chrome.action.setIcon({ path: getIconPathsForBadge(count, items, checkedAt) });

  const style = BADGE_STYLES[getToolbarBadgeStyleKey(count, items, checkedAt)]
    ?? BADGE_STYLES.gray;

  await chrome.action.setBadgeBackgroundColor({ color: style.background });
  await chrome.action.setBadgeText({ text: String(count) });

  if (chrome.action.setBadgeTextColor) {
    await chrome.action.setBadgeTextColor({ color: style.text });
  }
}

async function showNotification(newItems) {
  const count = newItems.length;
  const title = count === 1
    ? `Новый pull request`
    : `Новых pull requests: ${count}`;

  const messages = newItems
    .slice(0, 3)
    .map((item) => `#${item.id} ${item.title}`);

  if (newItems.length > 3) {
    messages.push(`…и ещё ${newItems.length - 3}`);
  }

  const message = messages.join("\n");

  await chrome.notifications.create({
    type: "basic",
    iconUrl: "icons/icon-128.png",
    title,
    message,
    priority: 1,
    requireInteraction: false,
  });
}

async function approvePullRequest(pullRequestId) {
  const normalizedPullRequestId = normalizePullRequestId(pullRequestId);

  if (!normalizedPullRequestId) {
    throw new Error("Не передан идентификатор pull request.");
  }

  const config = await loadAdoConfig();
  const validationErrors = validateAdoConfig(config);

  if (validationErrors.length > 0) {
    throw new Error(`${validationErrors.join(" ")} Откройте настройки расширения.`);
  }

  const identity = await fetchConnectionIdentity(config);
  await setReviewerVoteApprove(config, normalizedPullRequestId, identity.id);

  const state = await forceRefreshAfterApprove(normalizedPullRequestId);

  return {
    approved: true,
    state,
    pullRequestId: normalizedPullRequestId,
  };
}

/**
 * Страница завершённых PR текущего пользователя для вкладки My.
 *
 * @param {{ skip?: unknown, top?: unknown }} [options]
 */
async function loadMyCompletedPullRequests(options = {}) {
  const config = await loadAdoConfig();
  const validationErrors = validateAdoConfig(config);

  if (validationErrors.length > 0) {
    throw new Error(`${validationErrors.join(" ")} Откройте настройки расширения.`);
  }

  const skip = Math.max(0, Number(options?.skip) || 0);
  const top = Math.max(1, Number(options?.top) || MY_COMPLETED_PAGE_SIZE);
  const identity = await fetchConnectionIdentity(config);
  const myCreatorId = MY_TAB_CREATOR_OVERRIDE_ID || identity.id;
  const { pullRequests, hasMore } = await listCompletedPullRequestsByCreator(
    config,
    myCreatorId,
    { skip, top },
  );
  const items = sortMyPullRequestsNewestFirst(
    pullRequests
      .map((pr) => mapPullRequestToItem(pr, config))
      .filter(Boolean),
  );

  return {
    items,
    hasMore,
    nextSkip: skip + pullRequests.length,
  };
}

/**
 * Комментаторы активного PR кроме автора — для ручного пинга в IM.
 *
 * @param {unknown} pullRequestId
 * @param {unknown} [creatorId]
 */
async function loadPullRequestImReminders(pullRequestId, creatorId) {
  const normalizedPullRequestId = normalizePullRequestId(pullRequestId);

  if (!normalizedPullRequestId) {
    throw new Error("Не передан идентификатор pull request.");
  }

  const config = await loadAdoConfig();
  const validationErrors = validateAdoConfig(config);

  if (validationErrors.length > 0) {
    throw new Error(`${validationErrors.join(" ")} Откройте настройки расширения.`);
  }

  const identity = await fetchConnectionIdentity(config);
  const excludeUserId = String(creatorId ?? "").trim()
    || MY_TAB_CREATOR_OVERRIDE_ID
    || identity.id;
  return listPullRequestImReminders(config, normalizedPullRequestId, excludeUserId);
}

/**
 * Открывает канал Hexa UI Contribute и вставляет черновик в композер.
 * Ждёт, пока страница догрузится и поле ввода появится на экране.
 * Сообщение не отправляется.
 *
 * @param {unknown} text
 * @param {unknown} html
 */
async function fillImContributeComposer(text, html) {
  const tabId = await openHexaUiContributeTab();
  const htmlText = String(html ?? "");
  const plainText = String(text ?? "");
  const deadline = Date.now() + IM_COMPOSER_READY_TIMEOUT_MS;

  while (Date.now() < deadline) {
    const tab = await chrome.tabs.get(tabId).catch(() => null);

    if (!tab) {
      return false;
    }

    if (tab.status === "complete" && await isSquadusComposerReady(tabId)) {
      await delay(IM_COMPOSER_SETTLE_MS);

      const settledTab = await chrome.tabs.get(tabId).catch(() => null);

      if (
        settledTab?.status === "complete"
        && await isSquadusComposerReady(tabId)
        && await insertIntoSquadusComposer(tabId, htmlText, plainText)
      ) {
        return true;
      }
    }

    await delay(IM_COMPOSER_POLL_MS);
  }

  return false;
}

async function openHexaUiContributeTab() {
  const [existing] = await chrome.tabs.query({
    url: `${HEXA_UI_CONTRIBUTE_WEB_URL}*`,
  });

  if (existing?.id) {
    await chrome.tabs.update(existing.id, { active: true });

    if (existing.windowId !== undefined) {
      await chrome.windows.update(existing.windowId, { focused: true });
    }

    return existing.id;
  }

  const created = await chrome.tabs.create({ url: HEXA_UI_CONTRIBUTE_WEB_URL });

  if (!created.id) {
    throw new Error("Не удалось открыть канал Hexa UI Contribute.");
  }

  return created.id;
}

/**
 * @param {number} tabId
 */
async function isSquadusComposerReady(tabId) {
  try {
    const [injection] = await chrome.scripting.executeScript({
      target: { tabId },
      world: "MAIN",
      func: isSquadusComposerMounted,
    });

    return injection?.result === true;
  } catch (_error) {
    return false;
  }
}

/**
 * @param {number} tabId
 * @param {string} html
 * @param {string} plain
 */
async function insertIntoSquadusComposer(tabId, html, plain) {
  try {
    const [injection] = await chrome.scripting.executeScript({
      target: { tabId },
      world: "MAIN",
      func: insertSquadusComposerDraft,
      args: [html, plain],
    });

    return injection?.result === true;
  } catch (_error) {
    return false;
  }
}

/**
 * Поле канала уже на экране и подключено к Lexical.
 * Выполняется внутри вкладки.
 */
function isSquadusComposerMounted() {
  if (document.readyState !== "complete") {
    return false;
  }

  return [...document.querySelectorAll(".editor-wrapper_textarea")].some((editable) => {
    if (!editable.__lexicalEditor) {
      return false;
    }

    const box = editable.getBoundingClientRect();
    return box.width > 0 && box.height > 0;
  });
}

/**
 * Вставляет HTML в композер Lexical на странице Squadus.
 * Выполняется внутри вкладки, без доступа к модулям расширения.
 *
 * @param {string} html
 * @param {string} plain
 */
function insertSquadusComposerDraft(html, plain) {
  const wait = (ms) => new Promise((resolve) => {
    setTimeout(resolve, ms);
  });

  return (async () => {
    const editable = [...document.querySelectorAll(".editor-wrapper_textarea")].find((node) => {
      if (!node.__lexicalEditor) {
        return false;
      }

      const box = node.getBoundingClientRect();
      return box.width > 0 && box.height > 0;
    });

    if (!editable?.__lexicalEditor) {
      return false;
    }

    const plainText = String(plain ?? "");
    const marker = (plainText.match(/\d{4,}/) ?? [
      plainText.replace(/[[\]()*_`]/g, ""),
    ])[0].replace(/\s+/g, " ").trim().slice(0, 24);
    editable.focus();
    editable.__lexicalEditor.focus?.();
    await wait(80);
    const selection = window.getSelection();

    if (!selection) {
      return false;
    }

    const range = document.createRange();
    range.selectNodeContents(editable);
    selection.removeAllRanges();
    selection.addRange(range);
    document.dispatchEvent(new Event("selectionchange"));

    const data = new DataTransfer();
    data.setData("text/html", html);
    data.setData("text/plain", plain);
    editable.dispatchEvent(new ClipboardEvent("paste", {
      bubbles: true,
      cancelable: true,
      clipboardData: data,
    }));
    await wait(200);

    const visible = editable.innerText.replace(/\s+/g, " ").trim();
    return marker ? visible.includes(marker) : visible.length > 0;
  })();
}

function normalizePullRequestId(pullRequestId) {
  if (pullRequestId === null || pullRequestId === undefined) {
    return null;
  }

  const normalizedPullRequestId = String(pullRequestId).trim();
  return normalizedPullRequestId || null;
}

async function forceRefreshAfterApprove(pullRequestId) {
  const startedAt = Date.now();
  let latestState = await refreshPullRequests("approve");

  while (
    hasPullRequest(latestState, pullRequestId)
    && Date.now() - startedAt < APPROVE_REFRESH_TIMEOUT_MS
  ) {
    await delay(APPROVE_REFRESH_INTERVAL_MS);
    latestState = await refreshPullRequests("approve");
  }

  return latestState;
}

function hasPullRequest(state, pullRequestId) {
  return Array.isArray(state?.items)
    && state.items.some((item) => String(item?.id ?? "") === pullRequestId);
}

function delay(ms) {
  return new Promise((resolve) => {
    setTimeout(resolve, ms);
  });
}
