import {
  formatWorkingElapsedMinutes,
  getReviewActivityAt,
  getWorkingElapsedMinutes,
} from "./working-time.mjs";

const IM_HOST = "im.kaspersky.com";
const IM_APP_PROTOCOL = "squadus";
const IM_REMINDER_GREETING = "Привет, посмотри, пожалуйста, мой PR";
const IM_REVIEWER_GROUP_FLAG = ":triangular_flag_on_post:";
const IM_REVIEWER_GROUP_TIME_AFTER_MINUTES = 5 * 60;
export const HEXA_UI_CONTRIBUTE_LABEL = "Hexa UI Contribute";
const HEXA_UI_CONTRIBUTE_PATH = "channel/hexa-ui-contribute";
export const HEXA_UI_CONTRIBUTE_WEB_URL = `https://${IM_HOST}/${HEXA_UI_CONTRIBUTE_PATH}`;

/**
 * Deep link десктопного Squadus. Схема из приложения:
 * `squadus://room?host=…&path=direct/{username}` или `path=channel/{name}`.
 *
 * @param {string} path
 */
export function buildImDesktopRoomLink(path) {
  const normalizedPath = String(path ?? "").replace(/^\/+/, "").trim();

  if (!normalizedPath) {
    throw new Error("Не передан путь чата IM.");
  }

  const params = new URLSearchParams({
    host: IM_HOST,
    path: normalizedPath,
  });

  return `${IM_APP_PROTOCOL}://room?${params.toString()}`;
}

/**
 * @param {string} username
 */
export function buildImDesktopDeepLink(username) {
  const normalizedUsername = String(username ?? "").trim();

  if (!normalizedUsername) {
    throw new Error("Не передан логин IM.");
  }

  return buildImDesktopRoomLink(`direct/${normalizedUsername}`);
}

/**
 * @param {string} path
 */
export function openImDesktopRoom(path) {
  const anchor = document.createElement("a");
  anchor.href = buildImDesktopRoomLink(path);
  anchor.rel = "noreferrer";
  document.body.append(anchor);
  anchor.click();
  anchor.remove();
}

/**
 * Открывает личку в приложении Squadus. Текст в композер нативного окна
 * из расширения подставить нельзя — черновик копируется в буфер в popup.
 *
 * @param {string} username
 */
export function openImDesktopChat(username) {
  const normalizedUsername = String(username ?? "").trim();

  if (!normalizedUsername) {
    throw new Error("Не передан логин IM.");
  }

  openImDesktopRoom(`direct/${normalizedUsername}`);
}

export function openImHexaUiContributeChannel() {
  const anchor = document.createElement("a");
  anchor.href = HEXA_UI_CONTRIBUTE_WEB_URL;
  anchor.target = "_blank";
  anchor.rel = "noreferrer";
  document.body.append(anchor);
  anchor.click();
  anchor.remove();
}

/**
 * @param {any} item
 * @returns {{ url: string, linkLabel: string, title: string, line: string, html: string }}
 */
function buildImPullRequestLine(item) {
  const url = typeof item?.url === "string" ? item.url.trim() : "";
  const title = typeof item?.title === "string" ? item.title.trim() : "";
  const id = String(item?.id ?? "").trim();
  const linkLabel = id ? `Pull Request ${id}:` : "Pull Request:";
  const titleSuffix = title ? ` ${title}` : "";
  const line = url
    ? `[${linkLabel}](${url})${titleSuffix}`
    : `${linkLabel}${titleSuffix}`;
  const html = url
    ? `<a href="${escapeHtml(url)}">${escapeHtml(linkLabel)}</a>${escapeHtml(titleSuffix)}`
    : escapeHtml(`${linkLabel}${titleSuffix}`);

  return { url, linkLabel, title, line, html };
}

/**
 * Первая строка черновика канала: ссылка на PR и полужирное название.
 *
 * @param {{ url: string, linkLabel: string, title: string }} pullRequest
 * @returns {{ text: string, html: string }}
 */
function buildImContributeHeading(pullRequest) {
  const title = pullRequest.title;
  const linkLabel = pullRequest.linkLabel;
  const url = pullRequest.url;
  const boldTitle = title.replaceAll("*", "\\*");
  const text = title
    ? (url ? `[${linkLabel}](${url}) *${boldTitle}*` : `${linkLabel} *${boldTitle}*`)
    : (url ? `*[${linkLabel}](${url})*` : `*${linkLabel}*`);
  const safeTitle = escapeHtml(title);
  const safeLabel = escapeHtml(linkLabel);
  const link = url ? `<a href="${escapeHtml(url)}">${safeLabel}</a>` : safeLabel;
  const html = title ? `${link} <strong>${safeTitle}</strong>` : `<strong>${link}</strong>`;

  return { text, html };
}

/**
 * @param {any} item
 * @returns {{
 *   greeting: string,
 *   url: string,
 *   linkLabel: string,
 *   title: string,
 *   text: string,
 * }}
 */
export function buildImReminderDraft(item) {
  const { url, linkLabel, title, line } = buildImPullRequestLine(item);

  return {
    greeting: IM_REMINDER_GREETING,
    url,
    linkLabel,
    title,
    text: `${IM_REMINDER_GREETING}\n${line}`.trim(),
  };
}

/**
 * Черновик в канал Hexa UI Contribute: ссылка на PR, обязательные группы без финального апрува
 * (флаг перед названием, теги участников сразу после названия, время в скобках только если
 * ожидание больше 5 рабочих часов), упоминания Waiting for the author и авторы незарезолвленных комментариев.
 * `html` — разметка, которую веб-композер Squadus вставляет как теги.
 *
 * @param {any} item
 * @param {{
 *   activeCommentAuthors?: Array<{ id?: string, imUsername?: string, displayName?: string }>,
 *   commenters?: Array<{ id?: string, imUsername?: string, displayName?: string }>,
 *   waitingForAuthorReviewers?: Array<{ id?: string, imUsername?: string, displayName?: string }>,
 *   reviewGroupCommentAt?: Record<string, string>,
 *   reviewGroupMembers?: Record<string, string[]>,
 *   checkedAt?: string,
 * }} [options]
 * @returns {{ text: string, html: string, url: string, linkLabel: string, title: string }}
 */
export function buildImContributeDraft(item, options = {}) {
  const pullRequest = buildImPullRequestLine(item);
  const groups = Array.isArray(item?.pendingReviewerGroupNames)
    ? item.pendingReviewerGroupNames
      .map((name) => formatImReviewerGroupLine(String(name ?? "").trim(), item, options))
      .filter(Boolean)
    : [];
  const activeCommentAuthors = Array.isArray(options.activeCommentAuthors)
    ? options.activeCommentAuthors
    : [];
  const knownImUsernames = collectKnownImUsernames([
    ...activeCommentAuthors,
    ...(Array.isArray(options.commenters) ? options.commenters : []),
  ]);
  const waitingPeople = Array.isArray(options.waitingForAuthorReviewers)
    ? options.waitingForAuthorReviewers
    : (Array.isArray(item?.waitingForAuthorReviewers) ? item.waitingForAuthorReviewers : []);
  const waitingMentions = waitingPeople.map((person) => {
    return formatImMentionLine(
      withKnownImUsername(person, knownImUsernames),
      "status «Waiting for the author»",
    );
  });
  const activeMentions = activeCommentAuthors.map((person) => {
    return formatImMentionLine(person, "unresolved comments");
  });
  const mentions = uniqueBlocks([...waitingMentions, ...activeMentions]);
  const sections = [
    [buildImContributeHeading(pullRequest)],
    groups,
    mentions,
  ].filter((section) => section.length > 0);

  return {
    url: pullRequest.url,
    linkLabel: pullRequest.linkLabel,
    title: pullRequest.title,
    text: sections
      .map((section) => section.map((block) => block.text).join("\n"))
      .join("\n\n")
      .trim(),
    html: sections
      .map((section) => section.map((block) => `<p>${block.html}</p>`).join(""))
      .join("<p><br></p>"),
  };
}

/**
 * Строка обязательной reviewer-группы: флаг и название, сразу после названия —
 * теги участников, время в скобках только если ожидание больше 5 рабочих часов.
 * Отсчёт — как у времени в метаданных карточки.
 * Если группа уже комментировала после последнего пуша, счётчик остановлен на её комментарии.
 *
 * @param {string} groupName
 * @param {any} item
 * @param {{
 *   reviewGroupCommentAt?: Record<string, string>,
 *   reviewGroupMembers?: Record<string, string[]>,
 *   checkedAt?: string,
 * }} [options]
 * @returns {{ text: string, html: string } | null}
 */
function formatImReviewerGroupLine(groupName, item, options = {}) {
  if (!groupName) {
    return null;
  }

  const from = getReviewActivityAt(item) || item?.createdAt || "";
  const stoppedAt = pickIsoAfter(options.reviewGroupCommentAt?.[groupName], from);
  const minutes = getWorkingElapsedMinutes(from, stoppedAt || options.checkedAt);
  const elapsed = minutes > IM_REVIEWER_GROUP_TIME_AFTER_MINUTES
    ? formatWorkingElapsedMinutes(minutes)
    : "";
  const mentions = formatImReviewerGroupMentions(options.reviewGroupMembers?.[groupName]);
  const timeText = elapsed ? `(${elapsed})` : "";
  const text = [
    `${IM_REVIEWER_GROUP_FLAG} ${groupName}`,
    mentions.text,
    timeText,
  ].filter(Boolean).join(" ");
  const html = [
    `<sq-lexical-emoji>${IM_REVIEWER_GROUP_FLAG}</sq-lexical-emoji> ${escapeHtml(groupName)}`,
    mentions.html,
    timeText ? escapeHtml(timeText) : "",
  ].filter(Boolean).join(" ");

  return { text, html };
}

/**
 * Теги участников группы в одну строку с названием.
 *
 * @param {unknown} usernames
 * @returns {{ text: string, html: string }}
 */
function formatImReviewerGroupMentions(usernames) {
  const blocks = [];
  const seen = new Set();
  const values = Array.isArray(usernames) ? usernames : [];

  for (const username of values) {
    const normalized = typeof username === "string" ? username.trim() : "";

    if (!normalized || seen.has(normalized)) {
      continue;
    }

    seen.add(normalized);
    const mention = formatImMentionLine({ imUsername: normalized });

    if (mention) {
      blocks.push(mention);
    }
  }

  return {
    text: blocks.map((block) => block.text).join(" "),
    html: blocks.map((block) => block.html).join(" "),
  };
}

/**
 * ISO-момент, если он позже `from`; иначе пустая строка.
 *
 * @param {unknown} value
 * @param {unknown} from
 * @returns {string}
 */
function pickIsoAfter(value, from) {
  const timestamp = Date.parse(String(value ?? ""));
  const fromTimestamp = Date.parse(String(from ?? ""));

  if (!Number.isFinite(timestamp) || !Number.isFinite(fromTimestamp)) {
    return "";
  }

  return timestamp > fromTimestamp ? String(value).trim() : "";
}

/**
 * Логин IM по id человека, если он уже известен по комментариям этого PR.
 *
 * @param {Array<{ id?: string, imUsername?: string }>} people
 * @returns {Map<string, string>}
 */
function collectKnownImUsernames(people) {
  const byId = new Map();

  for (const person of people) {
    const id = String(person?.id ?? "").trim();
    const username = typeof person?.imUsername === "string" ? person.imUsername.trim() : "";

    if (id && username && !byId.has(id)) {
      byId.set(id, username);
    }
  }

  return byId;
}

/**
 * @param {{ id?: string, imUsername?: string, displayName?: string }} person
 * @param {Map<string, string>} knownImUsernames
 */
function withKnownImUsername(person, knownImUsernames) {
  const username = typeof person?.imUsername === "string" ? person.imUsername.trim() : "";

  if (username) {
    return person;
  }

  const known = knownImUsernames.get(String(person?.id ?? "").trim());

  return known ? { ...person, imUsername: known } : person;
}

/**
 * Упоминание для композера Squadus. Обычный `@логин` остаётся текстом.
 * Тег получается из узла Lexical: span с data-lexical-mention-*.
 *
 * @param {{ imUsername?: string, displayName?: string }} person
 * @param {string} [note]
 * @returns {{ text: string, html: string } | null}
 */
function formatImMentionLine(person, note) {
  const username = typeof person?.imUsername === "string" ? person.imUsername.trim() : "";
  const displayName = String(person?.displayName ?? "").trim();
  const suffix = String(note ?? "").trim();
  const suffixText = suffix ? ` — ${suffix}` : "";

  if (username) {
    const safeUsername = escapeHtml(username);

    return {
      text: `@${username}${suffixText}`,
      html: `<span data-lexical-mention="true" data-lexical-mention-trigger="@" data-lexical-mention-value="${safeUsername}" data-lexical-mention-variant="common">@${safeUsername}</span>${escapeHtml(suffixText)}`,
    };
  }

  if (!displayName) {
    return null;
  }

  const name = `@${displayName}`;

  return {
    text: `${name}${suffixText}`,
    html: escapeHtml(`${name}${suffixText}`),
  };
}

/**
 * @param {string} value
 */
function escapeHtml(value) {
  return String(value)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

/**
 * @param {Array<{ text: string, html: string } | null | undefined>} blocks
 * @returns {Array<{ text: string, html: string }>}
 */
function uniqueBlocks(blocks) {
  const seen = new Set();
  const result = [];

  for (const block of blocks) {
    const text = String(block?.text ?? "").trim();

    if (!text || seen.has(text)) {
      continue;
    }

    seen.add(text);
    result.push(block);
  }

  return result;
}
