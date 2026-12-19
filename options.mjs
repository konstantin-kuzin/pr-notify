import {
  ADO_CONFIG_KEY,
  formatRepositoryUrl,
  loadAdoConfig,
  parseRepositoryUrl,
  validateAdoConfig,
} from "./ado-config.mjs";
import { compareNamesWithNumbers, searchReviewerGroupsByName } from "./ado-api.mjs";

const form = document.querySelector("#options-form");
const repositoryUrlInput = document.querySelector("#repository-url");
const groupMode = form.elements.namedItem("reviewerGroupMode");
const manualGroups = document.querySelector("#manual-groups");
const groupsFilterInput = document.querySelector("#groups-filter");
const groupsReloadButton = document.querySelector("#groups-reload");
const groupsStatus = document.querySelector("#groups-status");
const groupsList = document.querySelector("#groups-list");
const saveStatus = document.querySelector("#save-status");
const testNotificationButton = document.querySelector("#test-notification");
const notificationStatus = document.querySelector("#notification-status");

let groupDraft;
let groupsStatusLead = "";
let groupsStatusIsError = false;

void init();

async function init() {
  const config = await loadAdoConfig();
  repositoryUrlInput.value = formatRepositoryUrl(config);
  repositoryUrlInput.addEventListener("input", () => {
    repositoryUrlInput.setCustomValidity("");
    saveStatus.textContent = "";
  });

  groupDraft = {
    selectedGroupIds: config.selectedGroupIds,
    selectedGroupLabels: config.selectedGroupLabels,
  };
  groupMode.value = config.reviewerGroupMode;
  manualGroups.hidden = groupMode.value !== "manual";
  for (const radio of groupMode) {
    radio.addEventListener("change", () => {
      manualGroups.hidden = groupMode.value !== "manual";
      saveStatus.textContent = "";
      groupsStatusLead = "";
      paintGroupsStatus();
    });
  }

  groupsReloadButton.addEventListener("click", () => {
    void searchAndRememberGroups();
  });
  groupsFilterInput.addEventListener("keydown", (event) => {
    if (event.key === "Enter") {
      event.preventDefault();
      void searchAndRememberGroups();
    }
  });

  testNotificationButton?.addEventListener("click", async () => {
    testNotificationButton.disabled = true;
    notificationStatus.textContent = "";
    try {
      const result = await chrome.runtime.sendMessage({ type: "test-notification" });
      if (!result?.ok) {
        throw new Error(result?.error || "Не удалось создать уведомление.");
      }
      notificationStatus.textContent = "Chrome принял уведомление. Если баннер не появился, проверьте настройки уведомлений в системе.";
    } catch (error) {
      notificationStatus.textContent = error.message;
    } finally {
      testNotificationButton.disabled = false;
    }
  });

  form.addEventListener("submit", (event) => {
    event.preventDefault();
    void handleSubmit();
  });

  groupsStatusLead = "";
  groupsStatusIsError = false;
  renderRememberedGroups(groupDraft);
  paintGroupsStatus();
}

async function buildConfigForApi() {
  const connection = parseRepositoryUrl(repositoryUrlInput.value);
  if (!connection) {
    repositoryUrlInput.setCustomValidity("Вставьте HTTPS-ссылку на репозиторий Azure DevOps с /_git/ в адресе.");
    repositoryUrlInput.reportValidity();
    return null;
  }

  return { ...await loadAdoConfig(), ...connection };
}

function paintGroupsStatus() {
  groupsStatus.textContent = groupsStatusLead.trim();
  groupsStatus.classList.toggle("options__groups-status--err", groupsStatusIsError);
}

/**
 * @param {{ id: string, name?: string }[]} foundGroups
 */
function mergeFoundGroups(foundGroups) {
  const { selectedGroupIds: ids, selectedGroupLabels: labels } = groupDraft;
  let addedCount = 0;

  for (const group of foundGroups) {
    const id = String(group?.id ?? "").trim();

    if (!id) {
      continue;
    }

    if (!ids.includes(id)) {
      ids.push(id);
      addedCount += 1;
    }

    const name = String(group?.name ?? "").trim();
    labels[id] = name || labels[id] || id;
  }

  return addedCount;
}

function removeRememberedGroup(id) {
  groupDraft.selectedGroupIds = groupDraft.selectedGroupIds.filter((groupId) => groupId !== id);
  delete groupDraft.selectedGroupLabels[id];
  saveStatus.textContent = "";
  groupsStatusLead = "";
  renderRememberedGroups(groupDraft);
  paintGroupsStatus();
}

/**
 * @param {{ selectedGroupIds: string[], selectedGroupLabels: Record<string, string> }} config
 */
function renderRememberedGroups(config) {
  groupsList.textContent = "";
  const labels = config.selectedGroupLabels ?? {};
  const ids = (config.selectedGroupIds ?? [])
    .map((rawId) => String(rawId ?? "").trim())
    .filter(Boolean)
    .sort((left, right) => {
      const leftLabel = String(labels[left] ?? "").trim() || left;
      const rightLabel = String(labels[right] ?? "").trim() || right;
      return compareNamesWithNumbers(leftLabel, rightLabel) || left.localeCompare(right);
    });

  for (const id of ids) {
    groupsList.append(createRememberedRow(id, labels));
  }
}

/**
 * @param {string} id
 * @param {Record<string, string>} labels
 */
function createRememberedRow(id, labels) {
  const row = document.createElement("div");
  row.className = "options__selected-row";
  row.setAttribute("role", "listitem");

  const storedLabel = labels[id];
  const hasPrettyName = Boolean(storedLabel && storedLabel !== id);

  if (!hasPrettyName) {
    row.classList.add("options__selected-row--orphan");
  }

  const nameWrap = document.createElement("div");
  nameWrap.className = "options__selected-name";

  const title = document.createElement("span");
  title.textContent = hasPrettyName ? storedLabel : "Сохранённый идентификатор (нет названия)";
  nameWrap.append(title);

  if (!hasPrettyName) {
    const idLine = document.createElement("span");
    idLine.className = "options__selected-id";
    idLine.textContent = id;
    nameWrap.append(idLine);
  }

  const removeButton = document.createElement("button");
  removeButton.type = "button";
  removeButton.className = "options__selected-remove";
  removeButton.setAttribute("aria-label", "Удалить группу из списка");
  removeButton.textContent = "×";
  removeButton.addEventListener("click", () => {
    removeRememberedGroup(id);
  });

  row.append(nameWrap, removeButton);
  return row;
}

async function searchAndRememberGroups() {
  if (groupsReloadButton.disabled || manualGroups.hidden) {
    return;
  }
  groupsReloadButton.disabled = true;
  saveStatus.textContent = "";
  groupsStatusLead = "Поиск групп…";
  groupsStatusIsError = false;
  paintGroupsStatus();

  const config = await buildConfigForApi();
  if (!config) {
    groupsReloadButton.disabled = false;
    groupsStatusLead = "";
    paintGroupsStatus();
    return;
  }
  const errors = validateAdoConfig(config);

  if (errors.length > 0) {
    groupsReloadButton.disabled = false;
    groupsStatusLead = errors.join(" ");
    groupsStatusIsError = true;
    paintGroupsStatus();
    return;
  }

  const result = await searchReviewerGroupsByName(config, groupsFilterInput.value);
  groupsReloadButton.disabled = false;
  if (manualGroups.hidden) {
    return;
  }

  if (result.mode === "error") {
    groupsStatusLead = `Ошибка загрузки групп: ${result.error?.message ?? "неизвестно"}.`;
    groupsStatusIsError = true;
    paintGroupsStatus();
    return;
  }

  const added = mergeFoundGroups(result.groups);

  groupsStatusLead = result.note ?? "";

  if (added > 0) {
    groupsStatusLead = groupsStatusLead
      ? `${groupsStatusLead} Добавлено новых групп: ${added}.`
      : `Добавлено новых групп: ${added}.`;
  }

  groupsStatusIsError = false;
  renderRememberedGroups(groupDraft);
  paintGroupsStatus();
}

async function handleSubmit() {
  saveStatus.textContent = "";
  saveStatus.classList.remove("options__status--ok", "options__status--err");

  const config = await buildConfigForApi();
  if (!config) {
    return;
  }
  const merged = {
    ...config,
    ...groupDraft,
    reviewerGroupMode: groupMode.value,
  };

  const errors = validateAdoConfig(merged);
  if (merged.reviewerGroupMode === "manual") {
    if (groupsReloadButton.disabled) {
      errors.push("Дождитесь окончания поиска групп.");
    } else if (!merged.selectedGroupIds.length) {
      errors.push("Добавьте хотя бы одну группу или выберите «Мои группы».");
    }
  }

  if (errors.length > 0) {
    saveStatus.textContent = errors.join(" ");
    saveStatus.classList.add("options__status--err");
    return;
  }

  await chrome.storage.local.set({ [ADO_CONFIG_KEY]: merged });
  repositoryUrlInput.value = formatRepositoryUrl(merged);
  await requestDevAzureHostPermissionIfNeeded(merged.apiRoot);

  saveStatus.textContent = "Сохранено. Список PR обновится автоматически.";
  saveStatus.classList.add("options__status--ok");
}

async function requestDevAzureHostPermissionIfNeeded(apiRoot) {
  let hostname = "";

  try {
    hostname = new URL(apiRoot).hostname;
  } catch (_error) {
    return;
  }

  if (hostname !== "dev.azure.com") {
    return;
  }

  const origins = ["https://dev.azure.com/*"];
  const already = await chrome.permissions.contains({ origins });

  if (already) {
    return;
  }

  try {
    await chrome.permissions.request({ origins });
  } catch (_error) {
    // пользователь отказал — fetch к API в режиме сессии не сработает до выдачи прав
  }
}
