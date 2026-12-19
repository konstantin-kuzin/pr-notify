export const ADO_CONFIG_KEY = "adoConfig";

/** Defaults match прежний сценарий (Monorepo на корпоративном TFS). */
export const DEFAULT_ADO_CONFIG = {
  apiRoot: "https://hqrndtfs.avp.ru/tfs/DefaultCollection",
  project: "Monorepo",
  repositoryId: "Monorepo",
  /**
   * Версия REST API (`api-version` в запросах). На странице настроек не показывается —
   * меняйте здесь (или вручную в `chrome.storage.local` → `adoConfig`), если серверу нужна
   * другая версия (например `7.1` для dev.azure.com).
   */
  apiVersion: "6.0-preview",
  /**
   * `session` — куки браузера; `pat` — токен из поля `pat` ниже (без UI PAT можно задать в storage).
   * На странице настроек не показывается.
   */
  authMode: "session",
  pat: "",
  /** auto — группы из ADO, manual — сохранённый список. */
  reviewerGroupMode: "auto",
  /** Выбранные reviewer-группы пользователя (identity ids). */
  selectedGroupIds: [],
  /**
   * Отображаемые имена запомненных групп (id → название с последнего успешного поиска).
   */
  selectedGroupLabels: {},
};

export async function loadAdoConfig() {
  const stored = await chrome.storage.local.get(ADO_CONFIG_KEY);
  const partial = stored[ADO_CONFIG_KEY] ?? {};
  const raw = { ...DEFAULT_ADO_CONFIG, ...partial };
  const selectedGroupIds = normalizeSelectedIds(partial.selectedGroupIds);
  // До появления переключателя непустой список означал ручной выбор.
  const manual = partial.reviewerGroupMode === "manual"
    || (partial.reviewerGroupMode == null && selectedGroupIds.length > 0);

  return {
    ...raw,
    reviewerGroupMode: manual && selectedGroupIds.length ? "manual" : "auto",
    selectedGroupIds,
    selectedGroupLabels: normalizeSelectedGroupLabels(raw.selectedGroupLabels),
  };
}

/**
 * @param {unknown} value
 * @returns {Record<string, string>}
 */
export function normalizeSelectedGroupLabels(value) {
  if (value === null || typeof value !== "object" || Array.isArray(value)) {
    return {};
  }

  /** @type {Record<string, string>} */
  const out = {};

  for (const [rawId, rawName] of Object.entries(value)) {
    const id = String(rawId ?? "").trim();

    if (!id) {
      continue;
    }

    const name = String(rawName ?? "").trim();
    out[id] = name || id;
  }

  return out;
}

function normalizeSelectedIds(value) {
  if (!Array.isArray(value)) {
    return [];
  }

  return value.map((id) => String(id ?? "").trim()).filter(Boolean);
}

export function validateAdoConfig(config) {
  const errors = [];

  if (!config.apiRoot?.trim()) {
    errors.push("Укажите корень API (URL коллекции, например …/tfs/DefaultCollection).");
  }

  if (!config.project?.trim()) {
    errors.push("Укажите проект.");
  }

  if (!config.repositoryId?.trim()) {
    errors.push("Укажите репозиторий (имя или GUID).");
  }

  if (config.authMode === "pat" && !config.pat?.trim()) {
    errors.push("В режиме PAT укажите токен или переключитесь на «Сессия браузера».");
  }

  const ver = resolveApiVersion(config);

  if (!isPlausibleApiVersion(ver)) {
    errors.push(
      "Версия API: например 6.0-preview, 6.0 или 7.1 (как в документации к вашему серверу).",
    );
  }

  return errors;
}

export function resolveApiVersion(config) {
  const raw = config?.apiVersion ?? DEFAULT_ADO_CONFIG.apiVersion;
  return String(raw ?? "").trim() || DEFAULT_ADO_CONFIG.apiVersion;
}

function isPlausibleApiVersion(ver) {
  if (!ver || /[\s<>'"]/.test(ver)) {
    return false;
  }

  return /^\d+\.\d+([\w.-]+)?$/.test(ver);
}

export function normalizeApiRoot(apiRoot) {
  return String(apiRoot ?? "").replace(/\/+$/, "");
}

export function formatRepositoryUrl({ apiRoot, project, repositoryId }) {
  return `${normalizeApiRoot(apiRoot)}/${encodeURIComponent(project)}/_git/${encodeURIComponent(repositoryId)}`;
}

export function parseRepositoryUrl(value) {
  try {
    const url = new URL(value);
    if (url.protocol !== "https:" || url.username || url.password) {
      return null;
    }

    const parts = url.pathname.slice(1).split("/");
    const gitIndex = parts.findIndex((part) => part.toLowerCase() === "_git");
    if (gitIndex < 2 || !parts[gitIndex + 1]) {
      return null;
    }

    const root = parts.slice(0, gitIndex - 1);
    const isCloud = url.hostname === "dev.azure.com";
    if (isCloud ? root.length !== 1 : root[0].toLowerCase() === "tfs" && root.length < 2) {
      return null;
    }

    const names = parts.slice(0, gitIndex + 2).map(decodeURIComponent);
    if (names.some((name) => !name.trim() || /[\/\\\x00-\x1f]/.test(name))) {
      return null;
    }

    return {
      apiRoot: `${url.origin}/${root.join("/")}`,
      project: names[gitIndex - 1],
      repositoryId: names[gitIndex + 1],
    };
  } catch {
    return null;
  }
}
