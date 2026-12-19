import {
  normalizeApiRoot,
  resolveApiVersion,
} from "./ado-config.mjs";

const PAGE_SIZE = 100;
const MAX_RETRIES = 2;
const RETRY_BASE_MS = 900;
const MAX_CONCURRENT_FETCHES = 4;
let activeFetches = 0;
const fetchWaiters = [];
const IDENTITY_BATCH_SIZE = 40;
const REVIEWER_GROUPS_CACHE_TTL_MS = 24 * 60 * 60 * 1000;
const REVIEWER_GROUPS_CACHE_KEY = "prReviewerGroups";
const GROUP_MEMBER_IDS_CACHE_TTL_MS = 5 * 60 * 1000;
const groupMemberIdsCache = new Map();
const groupMemberUsernamesCache = new Map();
const commitTimestampCache = new Map();
const pushTimestampCache = new Map();

/**
 * @param {import("./ado-config.mjs").DEFAULT_ADO_CONFIG} config
 */
function buildAuthHeaders(config) {
  const headers = {
    Accept: "application/json",
  };

  if (config.authMode === "pat" && config.pat?.trim()) {
    const token = config.pat.trim();
    const basic = btoa(`:${token}`);
    headers.Authorization = `Basic ${basic}`;
  }

  return headers;
}

/**
 * @param {import("./ado-config.mjs").DEFAULT_ADO_CONFIG} config
 * @param {string} pathAndQuery
 */
export async function adoFetch(config, pathAndQuery, init = {}) {
  const root = normalizeApiRoot(config.apiRoot);
  const url = `${root}/${pathAndQuery.replace(/^\//, "")}`;
  const isWrite = ["POST", "PUT", "PATCH", "DELETE"].includes(
    (init.method ?? "GET").toUpperCase(),
  );

  const headers = {
    ...buildAuthHeaders(config),
    ...(init.headers ?? {}),
  };

  if (isWrite && !headers["Content-Type"]) {
    headers["Content-Type"] = "application/json";
  }

  let lastError = null;

  for (let attempt = 0; attempt <= MAX_RETRIES; attempt++) {
    try {
      return await withFetchSlot(() => readAdoResponse(url, init, headers, config));
    } catch (error) {
      if (error instanceof AdoHttpError) {
        throw error.error;
      }

      lastError = error instanceof Error ? error : new Error(String(error));

      if (attempt < MAX_RETRIES) {
        await delay(RETRY_BASE_MS * 2 ** attempt);
        continue;
      }
    }
  }

  const detail = lastError instanceof Error ? lastError.message : String(lastError ?? "");
  throw new Error(detail ? `${detail} (${pathAndQuery.split("?")[0]})` : "Запрос к Azure DevOps не выполнен.");
}

class AdoHttpError extends Error {
  /**
   * @param {Error} error
   */
  constructor(error) {
    super(error.message);
    this.error = error;
  }
}

async function readAdoResponse(url, init, headers, config) {
  const response = await fetch(url, {
    ...init,
    headers,
    credentials: config.authMode === "session" ? "include" : "omit",
    cache: "no-store",
  });

  if (response.status === 429) {
    throw new Error("Слишком много запросов (429): повторите позже.");
  }

  if (!response.ok) {
    throw new AdoHttpError(await buildAdoHttpError(response));
  }

  if (response.status === 204) {
    return null;
  }

  const text = await response.text();

  if (!text) {
    return null;
  }

  try {
    return JSON.parse(text);
  } catch (_error) {
    throw new AdoHttpError(new Error("Ответ API не является JSON."));
  }
}

async function buildAdoHttpError(response) {
  let detail = "";

  try {
    const text = await response.text();
    if (text) {
      const parsed = JSON.parse(text);
      detail = parsed?.message || parsed?.Message || "";
    }
  } catch (_error) {
    // ignore
  }

  const status = response.status;
  let base = mapStatusToMessage(status);

  if (status === 400 && detail) {
    if (/preview flag must be supplied|-preview/i.test(detail)) {
      base = "Для этой версии API сервер требует суффикс -preview (например 6.0-preview). Укажите это в настройках расширения.";
    } else if (/out of range|REST API version|api version/i.test(detail)) {
      base = "Версия REST API не подходит серверу. В настройках укажите поддерживаемый api-version (для on-prem часто 6.0-preview или 6.0).";
    }
  }

  if (detail && !looksSensitive(detail)) {
    return new Error(`${base} ${detail}`.trim());
  }

  return new Error(base);
}

function looksSensitive(text) {
  return /pat|password|token|authorization|bearer/i.test(text);
}

function mapStatusToMessage(status) {
  if (status === 401) {
    return "Доступ запрещён (401): войдите в Azure DevOps в браузере или укажите PAT в настройках.";
  }

  if (status === 403) {
    return "Недостаточно прав (403): проверьте права на репозиторий или PAT.";
  }

  if (status === 404) {
    return "Ресурс не найден (404): проверьте project, repository и корень API.";
  }

  if (status === 429) {
    return "Слишком много запросов (429): повторите позже.";
  }

  if (status >= 500) {
    return `Ошибка сервера Azure DevOps (${status}).`;
  }

  return `Ошибка HTTP ${status}.`;
}

function delay(ms) {
  return new Promise((resolve) => {
    setTimeout(resolve, ms);
  });
}

function withFetchSlot(run) {
  const execute = () => Promise.resolve().then(run);

  if (activeFetches < MAX_CONCURRENT_FETCHES) {
    activeFetches += 1;
    return execute().finally(releaseFetchSlot);
  }

  return new Promise((resolve, reject) => {
    fetchWaiters.push({ resolve, reject, run: execute });
  });
}

function releaseFetchSlot() {
  const next = fetchWaiters.shift();

  if (!next) {
    activeFetches -= 1;
    return;
  }

  Promise.resolve()
    .then(next.run)
    .then(next.resolve, next.reject)
    .finally(releaseFetchSlot);
}

/**
 * @param {import("./ado-config.mjs").DEFAULT_ADO_CONFIG} config
 */
export async function fetchConnectionIdentity(config) {
  const query = new URLSearchParams({
    connectOptions: "1",
    lastChangeId: "-1",
    lastChangeId64: "-1",
    "api-version": resolveApiVersion(config),
  });

  const data = await adoFetch(config, `_apis/connectionData?${query.toString()}`);
  const id = data?.authenticatedUser?.id;

  if (!id) {
    throw new Error("Не удалось определить текущего пользователя (connectionData).");
  }

  return {
    id: String(id),
    displayName: data?.authenticatedUser?.displayName ?? "",
  };
}

/**
 * Одна страница PR по searchCriteria (Git REST API).
 *
 * @param {import("./ado-config.mjs").DEFAULT_ADO_CONFIG} config
 * @param {{
 *   status?: string,
 *   reviewerId?: string | null,
 *   creatorId?: string | null,
 *   top?: number,
 *   skip?: number,
 * }} [criteria]
 */
async function listPullRequestsPage(config, criteria = {}) {
  const status = String(criteria?.status ?? "active").trim() || "active";
  const reviewerId = criteria?.reviewerId ?? null;
  const creatorId = criteria?.creatorId ?? null;
  const top = Math.max(1, Number(criteria?.top) || PAGE_SIZE);
  const skip = Math.max(0, Number(criteria?.skip) || 0);
  const project = encodeURIComponent(config.project.trim());
  const repo = encodeURIComponent(config.repositoryId.trim());
  const basePath = `${project}/_apis/git/repositories/${repo}/pullrequests`;

  const query = new URLSearchParams({
    "searchCriteria.status": status,
    "api-version": resolveApiVersion(config),
    "$top": String(top),
    "$skip": String(skip),
  });

  if (reviewerId) {
    query.set("searchCriteria.reviewerId", String(reviewerId).trim());
  }

  if (creatorId) {
    query.set("searchCriteria.creatorId", String(creatorId).trim());
  }

  const data = await adoFetch(config, `${basePath}?${query.toString()}`);
  return Array.isArray(data?.value) ? data.value : [];
}

/**
 * Список активных PR. При переданном reviewerId / creatorId сервер фильтрует через
 * searchCriteria (см. Git REST API), без обхода всех активных PR репозитория.
 *
 * @param {import("./ado-config.mjs").DEFAULT_ADO_CONFIG} config
 * @param {{ reviewerId?: string | null, creatorId?: string | null, allowedIds?: Set<string> }} [criteria]
 */
async function listActivePullRequests(config, criteria = {}) {
  const all = [];
  let skip = 0;

  for (;;) {
    const batch = await listPullRequestsPage(config, {
      status: "active",
      reviewerId: criteria?.reviewerId ?? null,
      creatorId: criteria?.creatorId ?? null,
      top: PAGE_SIZE,
      skip,
    });

    if (criteria.allowedIds) {
      // Отбрасываем чужие PR сразу, но пагинацию считаем по исходной странице.
      for (const pr of batch) {
        if (pr?.reviewers?.some((reviewer) => criteria.allowedIds.has(reviewer?.id))) {
          all.push(pr);
        }
      }
    } else {
      all.push(...batch);
    }

    if (batch.length < PAGE_SIZE) {
      break;
    }

    skip += PAGE_SIZE;
  }

  return all;
}

function dedupePullRequestsById(pullRequests) {
  const byId = new Map();

  for (const pr of pullRequests) {
    const pid = pr?.pullRequestId;

    if (pid == null) {
      continue;
    }

    if (!byId.has(pid)) {
      byId.set(pid, pr);
    }
  }

  return [...byId.values()];
}

/**
 * В авторежиме проверяем ревьюеров на каждой странице PR, в ручном
 * объединяем результаты параллельных запросов по отдельным ревьюерам.
 *
 * @param {import("./ado-config.mjs").DEFAULT_ADO_CONFIG} config
 * @param {string[]} reviewerIds
 */
export async function listActivePullRequestsForAllowedReviewers(config, reviewerIds) {
  const ids = [...new Set(reviewerIds.map(String).map((id) => id.trim()).filter(Boolean))];

  if (ids.length === 0) {
    return [];
  }

  if (config.reviewerGroupMode === "auto" && ids.length > 1) {
    const active = await listActivePullRequests(config, { allowedIds: new Set(ids) });
    return dedupePullRequestsById(active);
  }

  const batches = await Promise.all(
    ids.map((id) => listActivePullRequests(config, { reviewerId: id })),
  );
  return dedupePullRequestsById(batches.flat());
}

/**
 * Активные PR, созданные указанным пользователем.
 *
 * @param {import("./ado-config.mjs").DEFAULT_ADO_CONFIG} config
 * @param {string} creatorId
 */
export async function listActivePullRequestsByCreator(config, creatorId) {
  const id = String(creatorId ?? "").trim();

  if (!id) {
    return [];
  }

  return listActivePullRequests(config, { creatorId: id });
}

/**
 * Страница завершённых (Complete) PR, созданных указанным пользователем.
 *
 * @param {import("./ado-config.mjs").DEFAULT_ADO_CONFIG} config
 * @param {string} creatorId
 * @param {{ top?: number, skip?: number }} [options]
 * @returns {Promise<{ pullRequests: Array<any>, hasMore: boolean }>}
 */
export async function listCompletedPullRequestsByCreator(config, creatorId, options = {}) {
  const id = String(creatorId ?? "").trim();
  const top = Math.max(1, Number(options?.top) || 10);
  const skip = Math.max(0, Number(options?.skip) || 0);

  if (!id) {
    return { pullRequests: [], hasMore: false };
  }

  const pullRequests = await listPullRequestsPage(config, {
    status: "completed",
    creatorId: id,
    top,
    skip,
  });

  return {
    pullRequests,
    hasMore: pullRequests.length >= top,
  };
}

/**
 * TEMP для тестирования вкладки My: identity id вместо текущего пользователя.
 * После QA вернуть `null`.
 */
export const MY_TAB_CREATOR_OVERRIDE_ID = null;

const POLICY_TYPE_MINIMUM_REVIEWERS = "fa4e907d-c16b-4a4c-9dfa-4906e5d171dd";
const POLICY_TYPE_REQUIRED_REVIEWERS = "fd2167ab-b0be-447a-8ec8-39368250530e";
const POLICY_TYPE_COMMENT_REQUIREMENTS = "c6a1889d-b943-4856-b76f-9e46bb6b0df2";
const POLICY_TYPE_WORK_ITEM_LINKING = "40e92b44-2fe1-4dd6-b3d8-74a9c21d0c6e";
const POLICY_TYPE_BUILD = "0609b952-1397-4640-95ec-e00a01b2c241";
const POLICY_TYPE_STATUS = "cbdc66da-9728-4af8-aada-9a5a32e4a226";
/** В overview Policies ADO обычно не показывает — только при Complete. */
const POLICY_TYPE_MERGE_STRATEGY = "fa4e907d-c16b-4a4c-9dfa-4916e5d171ab";
const projectIdCache = new Map();

function resolvePolicyEvaluationsApiVersion(config) {
  const ver = resolveApiVersion(config);

  if (/preview\.\d+$/i.test(ver)) {
    return ver;
  }

  if (/preview$/i.test(ver)) {
    return `${ver}.1`;
  }

  return `${ver}-preview.1`;
}

function isGuidString(value) {
  return /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i.test(
    String(value ?? "").trim(),
  );
}

function projectIdCacheKey(config) {
  return [
    normalizeApiRoot(config.apiRoot),
    resolveApiVersion(config),
    String(config.project ?? "").trim().toLowerCase(),
  ].join("|");
}

/**
 * GUID проекта для artifactId policy evaluations.
 *
 * @param {import("./ado-config.mjs").DEFAULT_ADO_CONFIG} config
 * @param {any} [pullRequest]
 */
async function resolveProjectId(config, pullRequest = null) {
  const fromPr = normalizePlainText(
    pullRequest?.repository?.project?.id
      ?? pullRequest?.repository?.project?.Id
      ?? "",
  );

  if (isGuidString(fromPr)) {
    return fromPr;
  }

  const cacheKey = projectIdCacheKey(config);

  if (projectIdCache.has(cacheKey)) {
    return projectIdCache.get(cacheKey);
  }

  const projectSeg = encodeURIComponent(config.project.trim());
  const query = new URLSearchParams({
    "api-version": resolveApiVersion(config),
  });
  const data = await adoFetch(config, `_apis/projects/${projectSeg}?${query.toString()}`);
  const projectId = normalizePlainText(data?.id ?? data?.Id ?? "");

  if (!isGuidString(projectId)) {
    throw new Error("Не удалось определить GUID проекта для policy evaluations.");
  }

  projectIdCache.set(cacheKey, projectId);
  return projectId;
}

function buildPullRequestPolicyArtifactId(projectId, pullRequestId) {
  return `vstfs:///CodeReview/CodeReviewId/${projectId}/${pullRequestId}`;
}

/**
 * @param {import("./ado-config.mjs").DEFAULT_ADO_CONFIG} config
 * @param {any} pullRequest
 */
async function fetchPullRequestPolicyEvaluations(config, pullRequest) {
  const prId = pullRequest?.pullRequestId;

  if (prId == null) {
    return [];
  }

  const projectId = await resolveProjectId(config, pullRequest);
  const projectSeg = encodeURIComponent(
    normalizePlainText(
      pullRequest?.repository?.project?.name
        ?? pullRequest?.repository?.project?.Name
        ?? config.project,
    ),
  );
  const artifactId = buildPullRequestPolicyArtifactId(projectId, prId);
  const query = new URLSearchParams({
    artifactId,
    "api-version": resolvePolicyEvaluationsApiVersion(config),
  });
  const data = await adoFetch(
    config,
    `${projectSeg}/_apis/policy/evaluations?${query.toString()}`,
  );

  return Array.isArray(data?.value) ? data.value : Array.isArray(data) ? data : [];
}

/**
 * Статусы PR (для текстов Status policy, как в ADO UI).
 *
 * @param {import("./ado-config.mjs").DEFAULT_ADO_CONFIG} config
 * @param {any} pullRequest
 */
async function fetchPullRequestStatuses(config, pullRequest) {
  const prId = pullRequest?.pullRequestId;

  if (prId == null) {
    return [];
  }

  const projectSeg = encodeURIComponent(
    normalizePlainText(
      pullRequest?.repository?.project?.name
        ?? pullRequest?.repository?.project?.Name
        ?? config.project,
    ),
  );
  const repoSeg = encodeURIComponent(
    normalizePlainText(
      pullRequest?.repository?.id
        ?? pullRequest?.repository?.name
        ?? config.repositoryId,
    ),
  );
  const prIdSeg = encodeURIComponent(String(prId).trim());
  const query = new URLSearchParams({
    "api-version": resolveApiVersion(config),
  });
  const data = await adoFetch(
    config,
    `${projectSeg}/_apis/git/repositories/${repoSeg}/pullRequests/${prIdSeg}/statuses?${query.toString()}`,
  );

  return Array.isArray(data?.value) ? data.value : [];
}

/**
 * @param {Array<any>} statuses
 * @returns {Map<number, any>}
 */
function indexPullRequestStatusesById(statuses) {
  /** @type {Map<number, any>} */
  const byId = new Map();

  for (const status of statuses) {
    const id = Number(status?.id);

    if (!Number.isFinite(id)) {
      continue;
    }

    byId.set(id, status);
  }

  return byId;
}

/**
 * Политика видна в overview Policies ADO (Required или Optional):
 * включена, не удалена, не merge strategy, статус не approved/notApplicable.
 *
 * @param {any} evaluation
 */
function isOverviewPolicyEvaluation(evaluation) {
  const configuration = evaluation?.configuration;

  if (!configuration || typeof configuration !== "object") {
    return false;
  }

  if (configuration.isEnabled === false || configuration.isDeleted === true) {
    return false;
  }

  const typeId = normalizePlainText(configuration?.type?.id).toLowerCase();

  // Merge strategy в overview Policies не выводится — только при Complete.
  if (typeId === POLICY_TYPE_MERGE_STRATEGY) {
    return false;
  }

  const status = String(evaluation?.status ?? "").toLowerCase();

  return status !== "approved" && status !== "notapplicable";
}

/**
 * Required-политика (`isBlocking`), блокирующая Complete.
 *
 * @param {any} evaluation
 */
function isRequiredPolicyEvaluation(evaluation) {
  return evaluation?.configuration?.isBlocking === true;
}

function countBlockingIndividualReviewers(pullRequest) {
  const reviewers = Array.isArray(pullRequest?.reviewers) ? pullRequest.reviewers : [];

  return reviewers.filter((reviewer) => {
    if (reviewer?.isContainer === true) {
      return false;
    }

    return Number(reviewer?.vote ?? 0) < 0;
  }).length;
}

function countApprovedReviewers(pullRequest) {
  const reviewers = Array.isArray(pullRequest?.reviewers) ? pullRequest.reviewers : [];

  return reviewers.filter((reviewer) => {
    if (reviewer?.isContainer === true) {
      return false;
    }

    return Number(reviewer?.vote ?? 0) >= 10;
  }).length;
}

/**
 * Человекочитаемая причина в духе блока Policies в ADO (Required / Optional).
 *
 * @param {any} evaluation
 * @param {any} [pullRequest]
 * @param {Map<number, any>} [statusById]
 * @returns {string | null}
 */
function formatPolicyBlockingReason(evaluation, pullRequest = null, statusById = null) {
  const configuration = evaluation?.configuration ?? {};
  const settings = configuration?.settings && typeof configuration.settings === "object"
    ? configuration.settings
    : {};
  const context = evaluation?.context && typeof evaluation.context === "object"
    ? evaluation.context
    : {};
  const type = configuration?.type && typeof configuration.type === "object"
    ? configuration.type
    : {};
  const typeId = normalizePlainText(type.id).toLowerCase();
  const typeName = normalizePlainText(type.displayName);
  const status = String(evaluation?.status ?? "").toLowerCase();

  if (
    typeId === POLICY_TYPE_MINIMUM_REVIEWERS
    || /minimum (number of )?reviewers|minimum approval count|approval count/i.test(typeName)
  ) {
    const allowDownvotes = settings.allowDownvotes === true;
    const blockers = countBlockingIndividualReviewers(pullRequest);

    if (!allowDownvotes && blockers > 0) {
      return blockers === 1
        ? "1 reviewer is blocking"
        : `${blockers} reviewers are blocking`;
    }

    const minimum = Number(
      context.minimumApproverCount ?? settings.minimumApproverCount ?? NaN,
    );
    const actual = Number.isFinite(Number(
      context.approverCount
        ?? context.actualApproverCount
        ?? context.approvedCount
        ?? context.approveCount,
    ))
      ? Number(
        context.approverCount
          ?? context.actualApproverCount
          ?? context.approvedCount
          ?? context.approveCount,
      )
      : countApprovedReviewers(pullRequest);

    if (Number.isFinite(minimum) && minimum > 0) {
      return `${Number.isFinite(actual) ? actual : 0} of ${minimum} reviewers approved`;
    }

    return typeName || "Minimum number of reviewers";
  }

  if (
    typeId === POLICY_TYPE_REQUIRED_REVIEWERS
    || /^required reviewers$/i.test(typeName)
  ) {
    return "Required reviewers have not approved";
  }

  if (
    typeId === POLICY_TYPE_COMMENT_REQUIREMENTS
    || /^comment requirements$/i.test(typeName)
  ) {
    return "Not all comments resolved";
  }

  if (
    typeId === POLICY_TYPE_WORK_ITEM_LINKING
    || /work item linking/i.test(typeName)
  ) {
    return "Work items not linked";
  }

  if (typeId === POLICY_TYPE_BUILD || /^build$/i.test(typeName)) {
    const name = normalizePlainText(settings.displayName) || typeName || "Build";

    if (context.isExpired === true) {
      return `${name} expired`;
    }

    if (status === "running") {
      return `${name} — выполняется`;
    }

    if (status === "broken") {
      return `${name} — ошибка проверки`;
    }

    return name;
  }

  if (typeId === POLICY_TYPE_STATUS || /^status$/i.test(typeName)) {
    const latestStatusId = Number(context.latestStatusId);
    const linkedStatus = Number.isFinite(latestStatusId) && statusById instanceof Map
      ? statusById.get(latestStatusId)
      : null;
    const fromStatus = normalizePlainText(linkedStatus?.description);
    const name = fromStatus
      || normalizePlainText(settings.defaultDisplayName)
      || normalizePlainText(settings.displayName)
      || typeName
      || "Status";

    if (context.isExpired === true && !/\bexpired\b/i.test(name)) {
      return `${name} expired`;
    }

    return name;
  }

  const reason = normalizePlainText(settings.displayName)
    || normalizePlainText(settings.defaultDisplayName)
    || normalizePlainText(
      context.message
        ?? context.statusMessage
        ?? context.errorMessage
        ?? context.displayName
        ?? "",
    )
    || typeName;

  return reason || null;
}

/**
 * Для каждого PR подмешивает проблемы Policies из overview ADO:
 * - `blockingReasons` — Required (`isBlocking`), из‑за которых недоступен Complete;
 * - `optionalPolicyReasons` — Optional (не blocking), красные пункты в Optional.
 * Черновики (`isDraft`) пропускаются без запроса evaluations.
 *
 * @param {import("./ado-config.mjs").DEFAULT_ADO_CONFIG} config
 * @param {Array<any>} pullRequests
 */
export async function attachPullRequestBlockingReasons(config, pullRequests) {
  return Promise.all(
    pullRequests.map(async (pullRequest) => {
      const prId = pullRequest?.pullRequestId;

      if (prId == null) {
        return pullRequest;
      }

      if (pullRequest?.isDraft === true) {
        return pullRequest;
      }

      try {
        const [evaluations, statuses] = await Promise.all([
          fetchPullRequestPolicyEvaluations(config, pullRequest),
          fetchPullRequestStatuses(config, pullRequest).catch((error) => {
            logAdoError(`fetchPullRequestStatuses ${prId}`, error);
            return [];
          }),
        ]);
        const statusById = indexPullRequestStatusesById(statuses);
        const blockingReasons = [];
        const optionalPolicyReasons = [];
        const seen = new Set();

        for (const evaluation of evaluations) {
          if (!isOverviewPolicyEvaluation(evaluation)) {
            continue;
          }

          const reason = formatPolicyBlockingReason(evaluation, pullRequest, statusById);

          if (!reason || seen.has(reason)) {
            continue;
          }

          seen.add(reason);

          if (isRequiredPolicyEvaluation(evaluation)) {
            blockingReasons.push(reason);
          } else {
            optionalPolicyReasons.push(reason);
          }
        }

        return {
          ...pullRequest,
          blockingReasons,
          optionalPolicyReasons,
        };
      } catch (error) {
        logAdoError(`fetchPullRequestPolicyEvaluations ${prId}`, error);
        return {
          ...pullRequest,
          blockingReasons: null,
          optionalPolicyReasons: null,
        };
      }
    }),
  );
}

function hasPullRequestMergeConflicts(pullRequest) {
  return String(pullRequest?.mergeStatus ?? "").toLowerCase() === "conflicts";
}

/**
 * api-version для Git Conflicts (preview-ресурс).
 *
 * @param {import("./ado-config.mjs").DEFAULT_ADO_CONFIG} config
 */
function resolveConflictsApiVersion(config) {
  const ver = resolveApiVersion(config);

  if (/preview/i.test(ver)) {
    return ver;
  }

  return `${ver}-preview`;
}

/**
 * @param {string} conflictType
 */
function formatConflictTypeLabel(conflictType) {
  switch (String(conflictType ?? "").toLowerCase()) {
    case "addadd":
      return "Added in both";
    case "addrename":
      return "Added in source, renamed in target";
    case "deleteedit":
      return "Deleted in source, edited in target";
    case "deleterename":
      return "Deleted in source, renamed in target";
    case "directoryfile":
      return "Directory in source, file in target";
    case "filedirectory":
      return "File in source, directory in target";
    case "editdelete":
      return "Edited in source, deleted in target";
    case "editedit":
      return "Edited in both";
    case "renameadd":
      return "Renamed in source, added in target";
    case "renamedelete":
      return "Renamed in source, deleted in target";
    case "renamerename":
      return "Renamed in both";
    default:
      return normalizePlainText(conflictType) || "Conflict";
  }
}

/**
 * @param {number} count
 */
function formatConflictSummaryMessage(count) {
  if (count === 1) {
    return "1 conflict prevents automatic merging";
  }

  if (count > 1) {
    return `${count} conflicts prevent automatic merging`;
  }

  return "Conflict prevents automatic merging";
}

/**
 * @param {import("./ado-config.mjs").DEFAULT_ADO_CONFIG} config
 * @param {any} pullRequest
 */
async function fetchPullRequestConflicts(config, pullRequest) {
  const prId = pullRequest?.pullRequestId;

  if (prId == null) {
    return [];
  }

  const projectSeg = encodeURIComponent(
    normalizePlainText(
      pullRequest?.repository?.project?.name
        ?? pullRequest?.repository?.project?.Name
        ?? config.project,
    ),
  );
  const repoSeg = encodeURIComponent(
    normalizePlainText(
      pullRequest?.repository?.id
        ?? pullRequest?.repository?.name
        ?? config.repositoryId,
    ),
  );
  const prIdSeg = encodeURIComponent(String(prId).trim());
  const query = new URLSearchParams({
    "api-version": resolveConflictsApiVersion(config),
  });
  const data = await adoFetch(
    config,
    `${projectSeg}/_apis/git/repositories/${repoSeg}/pullRequests/${prIdSeg}/conflicts?${query.toString()}`,
  );

  return Array.isArray(data?.value) ? data.value : [];
}

/**
 * @param {Array<any>} conflicts
 */
function formatConflictText(conflicts) {
  const rows = Array.isArray(conflicts) ? conflicts : [];
  const fileLines = [];

  for (const conflict of rows) {
    const path = normalizePlainText(conflict?.conflictPath).replace(/^\//, "");
    const typeLabel = formatConflictTypeLabel(conflict?.conflictType);

    if (!path) {
      continue;
    }

    fileLines.push(`${path} — ${typeLabel}`);
  }

  const summary = formatConflictSummaryMessage(fileLines.length || rows.length);
  return fileLines.length > 0 ? `${summary}\n\n${fileLines.join("\n")}` : summary;
}

/**
 * Для PR с `mergeStatus: conflicts` подмешивает `conflictText` (как баннер Conflicts в ADO).
 *
 * @param {import("./ado-config.mjs").DEFAULT_ADO_CONFIG} config
 * @param {Array<any>} pullRequests
 */
export async function attachPullRequestConflictInfo(config, pullRequests) {
  return Promise.all(
    pullRequests.map(async (pullRequest) => {
      if (!hasPullRequestMergeConflicts(pullRequest)) {
        return pullRequest;
      }

      const prId = pullRequest?.pullRequestId;

      try {
        const conflicts = await fetchPullRequestConflicts(config, pullRequest);
        return {
          ...pullRequest,
          conflictText: formatConflictText(conflicts),
        };
      } catch (error) {
        logAdoError(`fetchPullRequestConflicts ${prId}`, error);
        return {
          ...pullRequest,
          conflictText: formatConflictSummaryMessage(0),
        };
      }
    }),
  );
}

/**
 * Активные PR текущего пользователя (создателя), включая черновики.
 *
 * @param {Array<any>} pullRequests
 */
export function filterMyPullRequests(pullRequests) {
  return pullRequests.filter((pullRequest) => isActivePullRequestStatus(pullRequest?.status));
}

/**
 * @param {Array<{ createdAt?: string | null, id?: string }>} items
 */
export function sortMyPullRequestsNewestFirst(items) {
  return [...items].sort((left, right) => {
    const leftTs = Date.parse(left?.createdAt ?? "") || 0;
    const rightTs = Date.parse(right?.createdAt ?? "") || 0;

    if (rightTs !== leftTs) {
      return rightTs - leftTs;
    }

    return String(right?.id ?? "").localeCompare(String(left?.id ?? ""), undefined, {
      numeric: true,
    });
  });
}

function commitTimestampCacheKey(config, project, repo, commitId) {
  return [
    normalizeApiRoot(config.apiRoot),
    resolveApiVersion(config),
    String(project),
    String(repo),
    String(commitId),
  ].join("|");
}

function pushTimestampCacheKey(config, project, repo, pushId) {
  return [
    normalizeApiRoot(config.apiRoot),
    resolveApiVersion(config),
    String(project),
    String(repo),
    String(pushId),
  ].join("|");
}

function pickPushMeta(ref) {
  const push = ref?.push ?? ref?.Push;

  if (!push || typeof push !== "object") {
    return { date: null, pushId: null };
  }

  const date = normalizeIsoDate(push.date ?? push.Date ?? "");
  const rawPushId = push.pushId ?? push.PushId;
  const pushId = rawPushId == null || rawPushId === "" ? null : rawPushId;

  return { date, pushId };
}

/** Дата коммита: committer ближе к моменту push (amend/rebase сохраняют старый author). */
function pickCommitterAuthorTimestamp(ref) {
  if (!ref || typeof ref !== "object") {
    return "";
  }

  const author = ref.author ?? ref.Author;
  const committer = ref.committer ?? ref.Committer;

  return normalizeIsoDate(
    committer?.date ?? committer?.Date ?? author?.date ?? author?.Date ?? "",
  ) ?? "";
}

async function fetchPushTimestamp(config, project, repo, pushId) {
  const normalizedPushId = String(pushId ?? "").trim();

  if (!normalizedPushId) {
    return "";
  }

  const cacheKey = pushTimestampCacheKey(config, project, repo, normalizedPushId);

  if (pushTimestampCache.has(cacheKey)) {
    return pushTimestampCache.get(cacheKey);
  }

  const projectSeg = encodeURIComponent(String(project).trim());
  const repoSeg = encodeURIComponent(String(repo).trim());
  const pushSeg = encodeURIComponent(normalizedPushId);
  const apiVersion = encodeURIComponent(resolveApiVersion(config));
  const path = `${projectSeg}/_apis/git/repositories/${repoSeg}/pushes/${pushSeg}?api-version=${apiVersion}`;
  const push = await adoFetch(config, path);
  const timestamp = normalizeIsoDate(push?.date ?? push?.Date ?? "") ?? "";

  pushTimestampCache.set(cacheKey, timestamp);
  return timestamp;
}

/** Время пуша: inline `push.date`, иначе `GET .../pushes/{pushId}`. Без fallback на author. */
async function resolvePushTimestampOnly(config, project, repo, ref) {
  const { date, pushId } = pickPushMeta(ref);

  if (date) {
    return date;
  }

  if (pushId == null) {
    return "";
  }

  try {
    return await fetchPushTimestamp(config, project, repo, pushId);
  } catch (error) {
    logAdoError(`fetchPushTimestamp ${pushId}`, error);
    return "";
  }
}

async function fetchCommitTimestamp(config, project, repo, commitId) {
  const cacheKey = commitTimestampCacheKey(config, project, repo, commitId);

  if (commitTimestampCache.has(cacheKey)) {
    return commitTimestampCache.get(cacheKey);
  }

  const projectSeg = encodeURIComponent(String(project).trim());
  const repoSeg = encodeURIComponent(String(repo).trim());
  const commitSeg = encodeURIComponent(String(commitId).trim());
  const apiVersion = encodeURIComponent(resolveApiVersion(config));
  const path = `${projectSeg}/_apis/git/repositories/${repoSeg}/commits/${commitSeg}?api-version=${apiVersion}`;
  const commit = await adoFetch(config, path);
  const pushTimestamp = await resolvePushTimestampOnly(config, project, repo, commit);
  const timestamp = pushTimestamp || pickCommitterAuthorTimestamp(commit);

  commitTimestampCache.set(cacheKey, timestamp);
  return timestamp;
}

/**
 * Один PR с полным description и (при includeCommits) списком коммитов с датами.
 *
 * @param {import("./ado-config.mjs").DEFAULT_ADO_CONFIG} config
 * @param {string} project
 * @param {string} repo
 * @param {number | string} pullRequestId
 */
async function fetchGitPullRequestById(config, project, repo, pullRequestId) {
  const projectSeg = encodeURIComponent(String(project).trim());
  const repoSeg = encodeURIComponent(String(repo).trim());
  const prIdSeg = encodeURIComponent(String(pullRequestId).trim());
  const query = new URLSearchParams({
    includeCommits: "true",
    "api-version": resolveApiVersion(config),
  });
  const path = `${projectSeg}/_apis/git/repositories/${repoSeg}/pullrequests/${prIdSeg}?${query.toString()}`;
  return adoFetch(config, path);
}

/**
 * `createdDate` последней итерации PR — момент последнего push в ветку PR.
 *
 * @param {import("./ado-config.mjs").DEFAULT_ADO_CONFIG} config
 * @param {string} project
 * @param {string} repo
 * @param {number | string} pullRequestId
 */
async function fetchLatestPullRequestIterationDate(config, project, repo, pullRequestId) {
  const projectSeg = encodeURIComponent(String(project).trim());
  const repoSeg = encodeURIComponent(String(repo).trim());
  const prIdSeg = encodeURIComponent(String(pullRequestId).trim());
  const query = new URLSearchParams({
    "api-version": resolveApiVersion(config),
  });
  const path = `${projectSeg}/_apis/git/repositories/${repoSeg}/pullRequests/${prIdSeg}/iterations?${query.toString()}`;
  const data = await adoFetch(config, path);
  const iterations = Array.isArray(data?.value) ? data.value : [];
  let latest = "";
  let latestTimestamp = Number.NEGATIVE_INFINITY;

  for (const iteration of iterations) {
    const createdAt = normalizeIsoDate(
      iteration?.createdDate ?? iteration?.CreatedDate ?? "",
    );

    if (!createdAt) {
      continue;
    }

    const timestamp = Date.parse(createdAt);

    if (!Number.isFinite(timestamp) || timestamp <= latestTimestamp) {
      continue;
    }

    latest = createdAt;
    latestTimestamp = timestamp;
  }

  return latest;
}

/**
 * Время пуша source: push (inline / GET push), GET commit, в конце — committer/author.
 */
async function resolveLastCommitAtFromPrDetail(config, detail, listPr, project, repo) {
  const sourceId = String(
    detail?.lastMergeSourceCommit?.commitId
      ?? detail?.lastMergeSourceCommit?.CommitId
      ?? listPr?.lastMergeSourceCommit?.commitId
      ?? listPr?.lastMergeSourceCommit?.CommitId
      ?? "",
  ).trim();

  if (!sourceId) {
    return "";
  }

  const commits = Array.isArray(detail?.commits) ? detail.commits : [];
  const hit = commits.find(
    (c) => String(c?.commitId ?? c?.CommitId ?? "").toLowerCase() === sourceId.toLowerCase(),
  );
  const commitRefs = [hit, detail?.lastMergeSourceCommit].filter(
    (ref) => ref && typeof ref === "object",
  );

  for (const ref of commitRefs) {
    const pushTimestamp = await resolvePushTimestampOnly(config, project, repo, ref);

    if (pushTimestamp) {
      return pushTimestamp;
    }
  }

  try {
    const fromCommit = await fetchCommitTimestamp(config, project, repo, sourceId);

    if (fromCommit) {
      return fromCommit;
    }
  } catch (_error) {
    // fallback на даты из PR ниже
  }

  for (const ref of commitRefs) {
    const commitTimestamp = pickCommitterAuthorTimestamp(ref);

    if (commitTimestamp) {
      return commitTimestamp;
    }
  }

  return "";
}

function groupMemberIdsCacheKey(config, groupIds) {
  return [
    normalizeApiRoot(config.apiRoot),
    resolveApiVersion(config),
    [...groupIds].sort().join(","),
  ].join("|");
}

function isIdentityUser(identity) {
  if (!identity || typeof identity !== "object") {
    return false;
  }

  if (identity.isContainer === true) {
    return false;
  }

  const schemaClassName = getIdentityProperty(identity, "SchemaClassName");

  if (schemaClassName) {
    return schemaClassName === "User";
  }

  return !identity.isContainer;
}

/**
 * User id всех участников reviewer-группы (ExpandedDown через Identities API).
 *
 * @param {import("./ado-config.mjs").DEFAULT_ADO_CONFIG} config
 * @param {string} groupId
 * @returns {Promise<Set<string>>}
 */
async function resolveGroupMemberIds(config, groupId) {
  const id = normalizePlainText(groupId);

  if (!id) {
    return new Set();
  }

  const cacheKey = groupMemberIdsCacheKey(config, [id]);
  const cached = groupMemberIdsCache.get(cacheKey);

  if (cached && Date.now() - cached.updatedAt <= GROUP_MEMBER_IDS_CACHE_TTL_MS) {
    return cached.memberIds;
  }

  const memberIds = await fetchGroupMemberIds(config, id);

  groupMemberIdsCache.set(cacheKey, {
    memberIds,
    updatedAt: Date.now(),
  });

  return memberIds;
}

/**
 * Участники одной группы: если в ответе Identities API есть пользователи — берём их,
 * иначе раскрываем вложенных членов группы дескрипторами.
 *
 * @param {import("./ado-config.mjs").DEFAULT_ADO_CONFIG} config
 * @param {string} groupId
 * @returns {Promise<Set<string>>}
 */
async function fetchGroupMemberIds(config, groupId) {
  const memberIds = new Set();

  try {
    const query = new URLSearchParams({
      identityIds: groupId,
      queryMembership: "ExpandedDown",
      "api-version": resolveApiVersion(config),
    });
    const data = await adoFetchIdentitiesApi(config, query);
    const identities = Array.isArray(data?.value) ? data.value : [];
    let foundUsers = false;

    for (const identity of identities) {
      if (!isIdentityUser(identity)) {
        continue;
      }

      const identityId = normalizePlainText(identity?.id);

      if (identityId) {
        memberIds.add(identityId);
        foundUsers = true;
      }
    }

    if (foundUsers) {
      return memberIds;
    }

    const groupIdentity = identities.find(
      (identity) => normalizePlainText(identity?.id) === groupId,
    );
    const nestedMemberIds = [
      ...(Array.isArray(groupIdentity?.memberIds) ? groupIdentity.memberIds : []),
      ...(Array.isArray(groupIdentity?.members) ? groupIdentity.members : [])
        .flatMap((entry) => getDescriptorCandidates(entry)),
    ]
      .map((value) => normalizePlainText(value))
      .filter(Boolean);

    if (nestedMemberIds.length === 0) {
      return memberIds;
    }

    const resolvedMembers = await resolveIdentityDescriptors(config, nestedMemberIds);

    for (const identity of resolvedMembers) {
      if (!isIdentityUser(identity)) {
        continue;
      }

      const identityId = normalizePlainText(identity?.id);

      if (identityId) {
        memberIds.add(identityId);
      }
    }
  } catch (error) {
    logAdoError(`fetchGroupMemberIds ${groupId}`, error);
  }

  return memberIds;
}

/**
 * Ник Squadus из почты, AD-аккаунта (`KL\user`) или латинского ФИО.
 * Домен и префикс до `\` срезаются, регистр нижний, запятые, пробелы и точки
 * схлопываются в одну точку. Пустые и не-ASCII значения не подходят.
 *
 * @param {unknown} value
 * @returns {string}
 */
function normalizeSquadusUsername(value) {
  if (typeof value !== "string") {
    return "";
  }

  let username = value.trim();

  if (!username || username === "null") {
    return "";
  }

  const at = username.indexOf("@");

  if (at >= 0) {
    username = username.slice(0, at);
  }

  const slash = username.indexOf("\\");

  if (slash >= 0) {
    username = username.slice(slash + 1);
  }

  username = username
    .toLowerCase()
    .replace(/,/g, " ")
    .replace(/[. ]+/g, ".")
    .replace(/^\./, "")
    .replace(/\.$/, "");

  if (!username || /[^\x20-\x7E]/.test(username)) {
    return "";
  }

  return username;
}

/**
 * @param {any} identity
 * @param {string} key
 */
function readIdentityField(identity, key) {
  const fromProperties = getIdentityProperty(identity, key);

  if (fromProperties) {
    return fromProperties;
  }

  const raw = identity?.properties?.[key];

  return typeof raw === "string" ? normalizePlainText(raw) : "";
}

/**
 * @param {any} identity
 * @returns {string}
 */
function imUsernameFromIdentity(identity) {
  const mailAndAccount = [
    readIdentityField(identity, "Mail"),
    readIdentityField(identity, "MailAddress"),
    identity?.mail,
    identity?.mailAddress,
    identity?.Mail,
    identity?.MailAddress,
    identity?.signInAddress,
    identity?.uniqueName,
    identity?.UniqueName,
    readIdentityField(identity, "Account"),
    identity?.accountName,
    identity?.AccountName,
    identity?.samAccountName,
  ];

  for (const candidate of mailAndAccount) {
    const username = normalizeSquadusUsername(candidate);

    if (username) {
      return username;
    }
  }

  const subHeader = firstNonEmpty(identity?.SubHeader, identity?.subHeader);

  if (subHeader && (subHeader.includes("@") || subHeader.includes("\\"))) {
    const username = normalizeSquadusUsername(subHeader);

    if (username) {
      return username;
    }
  }

  const names = [
    identity?.displayName,
    identity?.DisplayName,
    identity?.providerDisplayName,
    identity?.customDisplayName,
    identity?.FriendlyDisplayName,
    identity?.friendlyDisplayName,
  ];

  for (const candidate of names) {
    const username = normalizeSquadusUsername(candidate);

    if (username) {
      return username;
    }
  }

  return "";
}

/**
 * Участник группы, которого можно упомянуть. Контейнеры и вложенные группы пропускаются.
 *
 * @param {any} identity
 */
function isGroupMemberUser(identity) {
  if (!identity || typeof identity !== "object") {
    return false;
  }

  const identityType = normalizePlainText(
    identity.identityType ?? identity.IdentityType ?? identity.entityType ?? identity.EntityType,
  ).toLowerCase();

  if (
    identityType === "group"
    || identity.isContainer === true
    || identity.IsContainer === true
    || identity.IsWindowsGroup === true
    || identity.isWindowsGroup === true
    || identity.IsAadGroup === true
    || identity.isAadGroup === true
  ) {
    return false;
  }

  const schemaClassName = firstNonEmpty(
    getIdentityProperty(identity, "SchemaClassName"),
    identity.schemaClassName,
    identity.SchemaClassName,
  );

  if (schemaClassName) {
    return schemaClassName === "User";
  }

  if (identityType) {
    return identityType === "user";
  }

  return isIdentityUser(identity);
}

/**
 * @param {any} data
 * @returns {any[]}
 */
function extractIdentityList(data) {
  if (Array.isArray(data)) {
    return data;
  }

  if (!data || typeof data !== "object") {
    return [];
  }

  for (const key of ["identities", "Identities", "value", "Value", "members", "Members", "__wrappedArray"]) {
    if (Array.isArray(data[key])) {
      return data[key];
    }
  }

  return [];
}

/** Не тегаем в канале, даже если они состоят в reviewer-группе. */
const EXCLUDED_GROUP_MEMBER_USERNAMES = new Set([
  "pavel.vostrikov",
  "alexey.goreminsky",
]);

/**
 * @param {any[]} identities
 * @param {string} groupId
 * @returns {string[]}
 */
function usernamesFromIdentities(identities, groupId) {
  const seen = new Set();
  const usernames = [];

  for (const identity of identities) {
    if (!identity || typeof identity !== "object" || !isGroupMemberUser(identity)) {
      continue;
    }

    const id = normalizePlainText(
      identity.id ?? identity.Id ?? identity.TeamFoundationId ?? identity.teamFoundationId,
    );

    if (groupId && id === groupId) {
      continue;
    }

    const username = imUsernameFromIdentity(identity);

    if (!username || seen.has(username) || EXCLUDED_GROUP_MEMBER_USERNAMES.has(username)) {
      continue;
    }

    seen.add(username);
    usernames.push(username);
  }

  return usernames.sort((left, right) => compareNamesWithNumbers(left, right));
}

/**
 * Участники группы через legacy Identity API, которым пользуется TFS UI.
 *
 * @param {import("./ado-config.mjs").DEFAULT_ADO_CONFIG} config
 * @param {string} groupId
 */
async function fetchReadGroupMembers(config, groupId) {
  const project = encodeURIComponent(config.project.trim());
  const query = new URLSearchParams({
    __v: "5",
    scope: groupId,
    readMembers: "true",
    "api-version": "6.0",
  });

  return adoFetch(config, `${project}/_api/_identity/ReadGroupMembers?${query.toString()}`);
}

/**
 * Ники участников одной группы. Сначала `ReadGroupMembers`; если пользователей
 * нет, те же id добираются через Identities API.
 *
 * @param {import("./ado-config.mjs").DEFAULT_ADO_CONFIG} config
 * @param {string} groupId
 * @returns {Promise<string[]>}
 */
async function fetchGroupMemberUsernames(config, groupId) {
  try {
    const data = await fetchReadGroupMembers(config, groupId);
    const identities = extractIdentityList(data);
    const nestedMembers = identities.flatMap((identity) => {
      const members = identity?.members ?? identity?.Members;
      return Array.isArray(members) ? members : [];
    });
    const usernames = usernamesFromIdentities(
      identities.length > 0 && nestedMembers.length > 0
        ? [...identities, ...nestedMembers]
        : identities,
      groupId,
    );

    if (usernames.length > 0) {
      return usernames;
    }
  } catch (error) {
    logAdoError(`fetchReadGroupMembers ${groupId}`, error);
  }

  try {
    const memberIds = await resolveGroupMemberIds(config, groupId);

    if (memberIds.size === 0) {
      return [];
    }

    const identities = await resolveIdentityDescriptors(config, [...memberIds]);
    return usernamesFromIdentities(identities, groupId);
  } catch (error) {
    logAdoError(`fetchGroupMemberUsernames ${groupId}`, error);
    return [];
  }
}

/**
 * @param {import("./ado-config.mjs").DEFAULT_ADO_CONFIG} config
 * @param {string} groupId
 * @returns {Promise<string[]>}
 */
async function resolveGroupMemberUsernames(config, groupId) {
  const id = normalizePlainText(groupId);

  if (!id) {
    return [];
  }

  const cacheKey = `${groupMemberIdsCacheKey(config, [id])}|usernames`;
  const cached = groupMemberUsernamesCache.get(cacheKey);

  if (cached && Date.now() - cached.updatedAt <= GROUP_MEMBER_IDS_CACHE_TTL_MS) {
    return cached.usernames;
  }

  const usernames = await fetchGroupMemberUsernames(config, id);

  groupMemberUsernamesCache.set(cacheKey, {
    usernames,
    updatedAt: Date.now(),
  });

  return usernames;
}

/**
 * Ники Squadus участников каждой обязательной группы без апрува: `имя группы → логины`.
 *
 * @param {import("./ado-config.mjs").DEFAULT_ADO_CONFIG} config
 * @param {any} pullRequest
 * @returns {Promise<Record<string, string[]>>}
 */
async function resolveReviewGroupMembers(config, pullRequest) {
  const groups = listPendingReviewerGroups(pullRequest);
  const entries = await Promise.all(groups.map(async (group) => [
    group.name,
    group.id ? await resolveGroupMemberUsernames(config, group.id) : [],
  ]));

  return Object.fromEntries(entries);
}

/**
 * Участники каждой из групп: `Map<groupId, Set<userId>>`.
 *
 * @param {import("./ado-config.mjs").DEFAULT_ADO_CONFIG} config
 * @param {Iterable<string>|null|undefined} groupIds
 * @returns {Promise<Map<string, Set<string>>>}
 */
export async function resolveGroupMemberIdsByGroupId(config, groupIds) {
  const ids = [...new Set([...(groupIds ?? [])]
    .map((groupId) => normalizePlainText(groupId))
    .filter(Boolean))];
  const entries = await Promise.all(
    ids.map(async (groupId) => [groupId, await resolveGroupMemberIds(config, groupId)]),
  );

  return new Map(entries);
}

/**
 * В авторежиме учитываем только группы, назначенные на конкретный PR.
 * В ручном режиме по-прежнему учитываем комментарии всего выбранного списка.
 *
 * @param {import("./ado-config.mjs").DEFAULT_ADO_CONFIG} config
 * @param {Array<any>} pullRequests
 * @returns {Promise<Map<number|string, Set<string>>>}
 */
export async function resolveConfiguredGroupMemberIds(config, pullRequests) {
  const selected = new Set(normalizeConfiguredGroupIds(config));
  const groupIdsByPr = new Map();
  const needed = new Set();

  for (const pr of pullRequests) {
    const ids = config.reviewerGroupMode === "auto"
      ? (pr.reviewers ?? []).map((reviewer) => reviewer?.id).filter((id) => selected.has(id))
      : selected;
    groupIdsByPr.set(pr.pullRequestId, ids);
    for (const id of ids) {
      needed.add(id);
    }
  }

  const members = await resolveGroupMemberIdsByGroupId(config, needed);
  const membersByPr = new Map();
  for (const [prId, groupIds] of groupIdsByPr) {
    const users = new Set();
    for (const groupId of groupIds) {
      for (const userId of members.get(groupId) ?? []) {
        users.add(userId);
      }
    }
    membersByPr.set(prId, users);
  }
  return membersByPr;
}

/**
 * @param {import("./ado-config.mjs").DEFAULT_ADO_CONFIG} config
 * @param {string} project
 * @param {string} repo
 * @param {number | string} pullRequestId
 */
async function fetchGitPullRequestThreads(config, project, repo, pullRequestId) {
  const projectSeg = encodeURIComponent(String(project).trim());
  const repoSeg = encodeURIComponent(String(repo).trim());
  const prIdSeg = encodeURIComponent(String(pullRequestId).trim());
  const query = new URLSearchParams({
    "api-version": resolveApiVersion(config),
  });
  const path = `${projectSeg}/_apis/git/repositories/${repoSeg}/pullRequests/${prIdSeg}/threads?${query.toString()}`;
  const data = await adoFetch(config, path);
  return Array.isArray(data?.value) ? data.value : [];
}

/** За одну проверку читаем треды один раз, даже если PR есть на обеих вкладках. */
export async function loadPullRequestThreadsById(config, pullRequests) {
  const unique = new Map(pullRequests.map((pr) => [String(pr.pullRequestId), pr]));
  const threadsById = new Map();
  await Promise.all([...unique].map(async ([id, pr]) => {
    const project = pr.repository?.project?.id ?? pr.repository?.project?.name ?? config.project;
    const repo = pr.repository?.id ?? pr.repository?.name ?? config.repositoryId;
    try {
      threadsById.set(id, await fetchGitPullRequestThreads(config, project, repo, id));
    } catch (error) {
      // Отсутствие ключа отличает сбой запроса от PR без комментариев.
      logAdoError(`fetchGitPullRequestThreads ${id}`, error);
    }
  }));
  return threadsById;
}

function isUserPullRequestComment(comment) {
  if (!comment || typeof comment !== "object" || comment.isDeleted === true) {
    return false;
  }

  const commentType = normalizePlainText(comment.commentType ?? comment.CommentType).toLowerCase();

  if (commentType === "system" || commentType === "3") {
    return false;
  }

  const author = comment.author ?? comment.Author;

  if (!author || typeof author !== "object" || author.isContainer === true) {
    return false;
  }

  return Boolean(normalizePlainText(author.id ?? author.Id));
}

/**
 * Последний комментарий участника reviewer-группы, который **открывает тред**
 * (`comments[0]`). Ответы внутри ветки не учитываются.
 *
 * @param {Array<any>} threads
 * @param {Set<string>} memberIds
 */
function resolveLatestGroupMemberComment(threads, memberIds) {
  if (memberIds.size === 0 || !Array.isArray(threads)) {
    return "";
  }

  let latest = "";
  let latestTimestamp = Number.NEGATIVE_INFINITY;

  for (const thread of threads) {
    if (thread?.isDeleted === true) {
      continue;
    }

    const comments = Array.isArray(thread?.comments) ? thread.comments : [];
    const comment = comments[0];

    if (!isUserPullRequestComment(comment)) {
      continue;
    }

    const authorId = normalizePlainText(
      comment.author?.id ?? comment.Author?.Id ?? "",
    );

    if (!memberIds.has(authorId)) {
      continue;
    }

    const publishedAt = normalizeIsoDate(
      comment.publishedDate ?? comment.PublishedDate ?? "",
    );

    if (!publishedAt) {
      continue;
    }

    const publishedTimestamp = Date.parse(publishedAt);

    if (!Number.isFinite(publishedTimestamp)) {
      continue;
    }

    if (publishedTimestamp > latestTimestamp) {
      latest = publishedAt;
      latestTimestamp = publishedTimestamp;
    }
  }

  return latest;
}

function readAdoPropertyValue(container, key) {
  if (!container || typeof container !== "object") {
    return "";
  }

  const properties = container.properties ?? container.Properties ?? container;
  const raw = properties?.[key];

  if (raw == null) {
    return "";
  }

  if (typeof raw === "object") {
    return normalizePlainText(raw.$value ?? raw.value ?? "");
  }

  return normalizePlainText(raw);
}

function readDraftNowSetFlag(thread, comment) {
  return (
    readAdoPropertyValue(thread, "CodeReviewIsDraftNowSet")
    || readAdoPropertyValue(thread, "CodeReviewIsDraftUpdated")
    || readAdoPropertyValue(comment, "CodeReviewIsDraftNowSet")
    || readAdoPropertyValue(comment, "CodeReviewIsDraftUpdated")
  ).toLowerCase();
}

function isMarkedAsDraftText(text) {
  return text.includes("as a draft")
    || text.includes("as draft")
    || text.includes("черновик");
}

function isPublishedFromDraftText(text) {
  return text.includes("published the pull request") || text.includes("опубликовал");
}

/**
 * Последняя публикация PR из черновика: системный тред `IsDraftUpdate`
 * (или текст «published the pull request»). Перевод обратно в черновик не учитывается.
 *
 * @param {Array<any>} threads
 */
function resolveLatestPublishedFromDraftAt(threads) {
  if (!Array.isArray(threads)) {
    return "";
  }

  /** @type {string[]} */
  const dates = [];

  for (const thread of threads) {
    if (thread?.isDeleted === true) {
      continue;
    }

    const comments = Array.isArray(thread?.comments) ? thread.comments : [];
    const comment = comments[0];
    const threadType = readAdoPropertyValue(thread, "CodeReviewThreadType").toLowerCase();
    const text = comments
      .map((entry) => normalizePlainText(entry?.content ?? entry?.Content))
      .filter(Boolean)
      .join(" ")
      .toLowerCase();
    const isDraftUpdate = threadType === "isdraftupdate";
    const publishedText = isPublishedFromDraftText(text);

    if (!isDraftUpdate && !publishedText) {
      continue;
    }

    const markedAsDraft = isMarkedAsDraftText(text) && !publishedText;
    const draftNow = readDraftNowSetFlag(thread, comment);
    const markedDraftFlag = draftNow === "true" || draftNow === "1" || draftNow === "yes";

    if (markedAsDraft || markedDraftFlag) {
      continue;
    }

    const publishedAt = normalizeIsoDate(
      comment?.publishedDate
      ?? comment?.PublishedDate
      ?? thread?.publishedDate
      ?? thread?.lastUpdatedDate
      ?? "",
    );

    if (publishedAt) {
      dates.push(publishedAt);
    }
  }

  return pickLatestIsoDate(...dates) || "";
}

function isWaitingForAuthorVoteEvent(thread, comment) {
  const vote = Number(
    readAdoPropertyValue(thread, "CodeReviewVoteResult")
    || readAdoPropertyValue(comment, "CodeReviewVoteResult"),
  );

  if (vote === -5) {
    return true;
  }

  const content = normalizePlainText(comment?.content ?? comment?.Content).toLowerCase();
  return content.includes("voted waiting for the author");
}

/**
 * Время последнего голоса Waiting for the author в тредах PR.
 *
 * @param {Array<any>} threads
 * @param {Iterable<string>} [reviewerIds]
 */
function resolveLatestWaitingForAuthorVoteAt(threads, reviewerIds = []) {
  if (!Array.isArray(threads)) {
    return "";
  }

  const allowedAuthorIds = new Set(
    [...reviewerIds].map((id) => normalizePlainText(id)).filter(Boolean),
  );
  /** @type {string[]} */
  const preferredDates = [];
  /** @type {string[]} */
  const anyDates = [];

  for (const thread of threads) {
    if (thread?.isDeleted === true) {
      continue;
    }

    const comments = Array.isArray(thread?.comments) ? thread.comments : [];

    for (const comment of comments) {
      if (comment?.isDeleted === true || !isWaitingForAuthorVoteEvent(thread, comment)) {
        continue;
      }

      const publishedAt = normalizeIsoDate(
        comment.publishedDate
        ?? comment.PublishedDate
        ?? thread.publishedDate
        ?? thread.lastUpdatedDate
        ?? "",
      );

      if (!publishedAt) {
        continue;
      }

      anyDates.push(publishedAt);

      const authorId = normalizePlainText(
        comment.author?.id ?? comment.Author?.id ?? comment.Author?.Id ?? "",
      );

      if (allowedAuthorIds.size === 0 || !authorId || allowedAuthorIds.has(authorId)) {
        preferredDates.push(publishedAt);
      }
    }
  }

  return pickLatestIsoDate(...(preferredDates.length > 0 ? preferredDates : anyDates)) || "";
}

function getCommentAuthor(comment) {
  return comment?.author ?? comment?.Author ?? null;
}

function getCommentAuthorId(comment) {
  const author = getCommentAuthor(comment);
  return normalizePlainText(author?.id ?? author?.Id);
}

/** Учитываем ответы, но не правки. ID комментария сравниваем внутри его треда. */
export function getCommentActivity(threads, previousIds, { currentUserId, memberIds, creatorId }) {
  const commentIds = { ...previousIds };
  let newComments = 0;
  let preview = "";
  let latestAt = "";
  let firstReviewAt = "";
  const myId = currentUserId.toLowerCase();

  for (const thread of threads ?? []) {
    if (thread?.isDeleted || !Array.isArray(thread?.comments)) {
      continue;
    }

    const key = String(thread.id ?? thread.Id ?? 0);
    for (const comment of thread.comments) {
      if (!comment || comment.isDeleted) {
        continue;
      }

      const authorId = getCommentAuthorId(comment);
      const mine = authorId.toLowerCase() === myId;
      const human = isUserPullRequestComment(comment);
      if (mine || (authorId !== creatorId && memberIds?.has(authorId))) {
        const vote = readAdoPropertyValue(thread, "CodeReviewVoteResult")
          || readAdoPropertyValue(comment, "CodeReviewVoteResult");
        if (human || [10, 5, -5, -10].includes(Number(vote))) {
          const at = normalizeIsoDate(comment.publishedDate ?? comment.PublishedDate);
          if (at && (!firstReviewAt || at < firstReviewAt)) {
            firstReviewAt = at;
          }
        }
      }

      const id = Number(comment.id ?? comment.Id);
      if (!human || mine || !Number.isSafeInteger(id) || id <= 0) {
        continue;
      }

      if (previousIds && id > (previousIds[key] ?? 0)) {
        newComments += 1;
        const at = normalizeIsoDate(comment.publishedDate ?? comment.PublishedDate) ?? "";
        if (at >= latestAt) {
          latestAt = at;
          const author = getCommentAuthor(comment);
          const name = normalizePlainText(author.displayName ?? author.DisplayName);
          const text = normalizePlainText(comment.content ?? comment.Content);
          preview = [name, text].filter(Boolean).join(" — ");
          if (preview.length > 160) {
            preview = preview.slice(0, 159) + "…";
          }
        }
      }
      commentIds[key] = Math.max(commentIds[key] ?? 0, id);
    }
  }

  return { commentIds: threads ? commentIds : previousIds, newComments, preview, firstReviewAt };
}

function extractEmailAddress(value) {
  const match = normalizePlainText(value).match(/[A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,}/i);
  return match ? match[0] : "";
}

function imUsernameFromEmail(email) {
  const address = extractEmailAddress(email);

  if (!address) {
    return "";
  }

  const localPart = address.split("@")[0]?.trim().toLowerCase() ?? "";
  return /^[a-z0-9._-]+$/.test(localPart) ? localPart : "";
}

function pickAuthorEmail(author) {
  if (!author || typeof author !== "object") {
    return "";
  }

  return firstNonEmpty(
    extractEmailAddress(author.uniqueName ?? author.UniqueName),
    extractEmailAddress(author.mailAddress ?? author.MailAddress),
    extractEmailAddress(author.email ?? author.Email),
  );
}

function mapThreadCommentAuthor(comment) {
  const author = getCommentAuthor(comment);
  const id = getCommentAuthorId(comment);

  if (!id) {
    return null;
  }

  const email = pickAuthorEmail(author);

  return {
    id,
    displayName: firstNonEmpty(
      author?.displayName,
      author?.DisplayName,
      author?.uniqueName,
      author?.UniqueName,
      id,
    ),
    uniqueName: normalizePlainText(author?.uniqueName ?? author?.UniqueName),
    email,
    imUsername: imUsernameFromEmail(email),
  };
}

/**
 * Уникальные авторы человеческих комментариев в PR, кроме текущего пользователя.
 *
 * @param {Array<any>} threads
 * @param {string} currentUserId
 */
function collectPullRequestCommentAuthors(threads, currentUserId) {
  const myId = normalizePlainText(currentUserId);

  if (!myId || !Array.isArray(threads)) {
    return [];
  }

  /** @type {Map<string, ReturnType<typeof mapThreadCommentAuthor>>} */
  const byId = new Map();

  for (const thread of threads) {
    if (thread?.isDeleted === true) {
      continue;
    }

    const comments = Array.isArray(thread?.comments) ? thread.comments : [];

    for (const comment of comments) {
      if (!isUserPullRequestComment(comment)) {
        continue;
      }

      const authorId = getCommentAuthorId(comment);

      if (!authorId || authorId === myId || byId.has(authorId)) {
        continue;
      }

      const mapped = mapThreadCommentAuthor(comment);

      if (mapped) {
        byId.set(authorId, mapped);
      }
    }
  }

  return [...byId.values()];
}

/**
 * Незарезолвленный тред: Active / Pending (и пустой статус).
 *
 * @param {any} thread
 */
function isUnresolvedCommentThread(thread) {
  if (!thread || thread.isDeleted === true) {
    return false;
  }

  const status = thread.status ?? thread.Status;

  if (status == null || status === "") {
    return true;
  }

  if (typeof status === "number") {
    return status === 1 || status === 6;
  }

  const normalized = String(status).toLowerCase();
  return normalized === "active" || normalized === "pending" || normalized === "unknown";
}

/**
 * Авторы человеческих комментариев в незарезолвленных тредах, кроме текущего пользователя.
 *
 * @param {Array<any>} threads
 * @param {string} currentUserId
 */
function collectActiveCommentAuthors(threads, currentUserId) {
  const myId = normalizePlainText(currentUserId);

  if (!myId || !Array.isArray(threads)) {
    return [];
  }

  /** @type {Map<string, ReturnType<typeof mapThreadCommentAuthor>>} */
  const byId = new Map();

  for (const thread of threads) {
    if (!isUnresolvedCommentThread(thread)) {
      continue;
    }

    const comments = Array.isArray(thread?.comments) ? thread.comments : [];

    for (const comment of comments) {
      if (!isUserPullRequestComment(comment)) {
        continue;
      }

      const authorId = getCommentAuthorId(comment);

      if (!authorId || authorId === myId || byId.has(authorId)) {
        continue;
      }

      const mapped = mapThreadCommentAuthor(comment);

      if (mapped) {
        byId.set(authorId, mapped);
      }
    }
  }

  return [...byId.values()];
}

/**
 * @param {import("./ado-config.mjs").DEFAULT_ADO_CONFIG} config
 * @param {Array<{ id: string, email: string, imUsername: string, uniqueName: string }>} people
 */
async function attachImUsernames(config, people) {
  const missing = people.filter((person) => !person.imUsername);

  if (missing.length === 0) {
    return;
  }

  const identities = await resolveIdentityDescriptors(
    config,
    missing.map((person) => person.id),
  );
  const identityById = new Map();

  for (const identity of identities) {
    const id = normalizePlainText(identity?.id);

    if (id) {
      identityById.set(id, identity);
    }
  }

  for (const person of missing) {
    const identity = identityById.get(person.id);

    if (!identity) {
      continue;
    }

    const email = firstNonEmpty(
      extractEmailAddress(getIdentityProperty(identity, "Mail")),
      extractEmailAddress(getIdentityProperty(identity, "MailAddress")),
      extractEmailAddress(identity?.uniqueName),
      extractEmailAddress(person.uniqueName),
    );

    if (!email) {
      continue;
    }

    person.email = email;
    person.imUsername = imUsernameFromEmail(email);
  }
}

/**
 * Комментаторы PR кроме автора и авторы незарезолвленных тредов — для напоминания в IM.
 *
 * @param {import("./ado-config.mjs").DEFAULT_ADO_CONFIG} config
 * @param {string | number} pullRequestId
 * @param {string} currentUserId
 * @returns {Promise<{
 *   commenters: Array<{
 *     id: string,
 *     displayName: string,
 *     uniqueName: string,
 *     email: string,
 *     imUsername: string,
 *   }>,
 *   activeCommentAuthors: Array<{
 *     id: string,
 *     displayName: string,
 *     uniqueName: string,
 *     email: string,
 *     imUsername: string,
 *   }>,
 *   waitingForAuthorReviewers: Array<{
 *     id: string,
 *     displayName: string,
 *     uniqueName: string,
 *     email: string,
 *     imUsername: string,
 *   }>,
 *   reviewGroupCommentAt: Record<string, string>,
 *   reviewGroupMembers: Record<string, string[]>,
 * }>}
 */
export async function listPullRequestImReminders(config, pullRequestId, currentUserId) {
  const prId = String(pullRequestId ?? "").trim();

  if (!prId) {
    throw new Error("Не передан идентификатор pull request.");
  }

  const project = config.project.trim();
  const repo = config.repositoryId.trim();
  const [threads, pullRequest] = await Promise.all([
    fetchGitPullRequestThreads(config, project, repo, prId),
    fetchGitPullRequestById(config, project, repo, prId).catch((error) => {
      logAdoError(`fetchGitPullRequestById ${prId}`, error);
      return null;
    }),
  ]);
  const commenters = collectPullRequestCommentAuthors(threads, currentUserId);
  const activeCommentAuthors = collectActiveCommentAuthors(threads, currentUserId);
  const waitingForAuthorReviewers = pullRequest
    ? listWaitingForAuthorReviewers(pullRequest)
    : null;

  try {
    await attachImUsernames(config, [
      ...commenters,
      ...activeCommentAuthors,
      ...waitingForAuthorReviewers ?? [],
    ]);
  } catch (error) {
    logAdoError(`attachImUsernames ${prId}`, error);
  }

  const byName = (left, right) => {
    const nameOrder = compareNamesWithNumbers(left.displayName, right.displayName);
    return nameOrder || left.id.localeCompare(right.id);
  };

  const [reviewGroupCommentAt, reviewGroupMembers] = await Promise.all([
    resolveReviewGroupCommentAt(config, pullRequest, threads),
    resolveReviewGroupMembers(config, pullRequest),
  ]);

  return {
    commenters: commenters.sort(byName),
    activeCommentAuthors: activeCommentAuthors.sort(byName),
    ...(Array.isArray(waitingForAuthorReviewers) ? { waitingForAuthorReviewers } : {}),
    reviewGroupCommentAt,
    reviewGroupMembers,
  };
}

/**
 * Последний комментарий участников каждой обязательной группы без апрува —
 * момент, на котором для этой группы останавливается счётчик ожидания ревью.
 * Группы без комментария в карте не попадают: их счётчик идёт с последнего пуша.
 *
 * @param {import("./ado-config.mjs").DEFAULT_ADO_CONFIG} config
 * @param {any} pullRequest
 * @param {Array<any>} threads
 * @returns {Promise<Record<string, string>>}
 */
async function resolveReviewGroupCommentAt(config, pullRequest, threads) {
  const groups = listPendingReviewerGroups(pullRequest);
  const memberIdsByGroupId = await resolveGroupMemberIdsByGroupId(
    config,
    groups.map((group) => group.id),
  );
  /** @type {Record<string, string>} */
  const commentAtByGroupName = {};

  for (const group of groups) {
    const memberIds = memberIdsByGroupId.get(group.id);
    const commentAt = resolveLatestGroupMemberComment(threads, memberIds ?? new Set());

    if (commentAt) {
      commentAtByGroupName[group.name] = commentAt;
    }
  }

  return commentAtByGroupName;
}

/**
 * Обогащает PR полным description, временем пуша source и (опционально) последним
 * комментарием участника reviewer-группы.
 *
 * @param {import("./ado-config.mjs").DEFAULT_ADO_CONFIG} config
 * @param {Array<any>} pullRequests
 * @param {Map<number|string, Set<string>>} [membersByPr]
 * @param {{ captureWaitingForAuthorVote?: boolean, currentUserId?: string, threadsById?: Map<string, any[]> }} [options]
 */
export async function attachPullRequestLastCommitTimes(
  config,
  pullRequests,
  membersByPr = new Map(),
  options = {},
) {
  const captureWaitingForAuthorVote = options.captureWaitingForAuthorVote === true;
  const currentUserId = normalizePlainText(options.currentUserId);

  return Promise.all(
    pullRequests.map(async (pullRequest) => {
      const prId = pullRequest?.pullRequestId;

      if (prId == null) {
        return pullRequest;
      }

      const project = pullRequest?.repository?.project?.id
        ?? pullRequest?.repository?.project?.name
        ?? config.project;
      const repo = pullRequest?.repository?.id
        ?? pullRequest?.repository?.name
        ?? config.repositoryId;

      try {
        const detail = await fetchGitPullRequestById(config, project, repo, prId);

        if (!detail || typeof detail !== "object") {
          return pullRequest;
        }

        const [lastCommitAtFromDetail, lastIterationAt] = await Promise.all([
          resolveLastCommitAtFromPrDetail(
            config,
            detail,
            pullRequest,
            project,
            repo,
          ),
          fetchLatestPullRequestIterationDate(config, project, repo, prId).catch((error) => {
            logAdoError(`fetchLatestPullRequestIterationDate ${prId}`, error);
            return "";
          }),
        ]);
        const lastCommitAt = pickLatestIsoDate(lastCommitAtFromDetail, lastIterationAt);

        const next = { ...pullRequest };

        if (detail.lastMergeSourceCommit?.commitId) {
          next.lastMergeSourceCommit = detail.lastMergeSourceCommit;
        }

        if (typeof detail.description === "string") {
          next.description = detail.description;
        }

        if (lastCommitAt) {
          next.lastCommitAt = lastCommitAt;
        }

        try {
          const threads = options.threadsById
            ? options.threadsById.get(String(prId)) ?? []
            : await fetchGitPullRequestThreads(config, project, repo, prId);
          const publishedFromDraftAt = resolveLatestPublishedFromDraftAt(threads);

          if (publishedFromDraftAt) {
            next.publishedFromDraftAt = publishedFromDraftAt;
          }

          const memberIds = membersByPr.get(prId) ?? new Set();
          if (memberIds.size > 0) {
            const lastGroupCommentAt = resolveLatestGroupMemberComment(threads, memberIds);

            if (lastGroupCommentAt) {
              next.lastGroupCommentAt = lastGroupCommentAt;
            }
          }

          if (captureWaitingForAuthorVote) {
            const lastWaitingForAuthorAt = resolveLatestWaitingForAuthorVoteAt(
              threads,
              [currentUserId, ...memberIds],
            );

            if (lastWaitingForAuthorAt) {
              next.lastWaitingForAuthorAt = lastWaitingForAuthorAt;
              next.lastGroupCommentAt = pickLatestIsoDate(
                next.lastGroupCommentAt,
                lastWaitingForAuthorAt,
              ) || lastWaitingForAuthorAt;
            }
          }
        } catch (error) {
          logAdoError(`fetchGitPullRequestThreads ${prId}`, error);
        }

        return next;
      } catch (error) {
        logAdoError(`fetchGitPullRequestById ${prId}`, error);
        return pullRequest;
      }
    }),
  );
}

function normalizePlainText(value) {
  return String(value ?? "")
    .replace(/\s+/g, " ")
    .trim();
}

/**
 * Абсолютный URL для загрузки в popup расширения (img src).
 */
function resolveExtensionAssetUrl(apiRoot, raw) {
  const url = normalizePlainText(raw);

  if (!url) {
    return "";
  }

  if (/^https?:\/\//i.test(url)) {
    return url;
  }

  if (url.startsWith("//")) {
    return `https:${url}`;
  }

  if (url.startsWith("/")) {
    try {
      const origin = new URL(normalizeApiRoot(apiRoot)).origin;
      return `${origin}${url}`;
    } catch (_error) {
      return url;
    }
  }

  return url;
}

/**
 * У Azure DevOps часто два источника аватара: GraphProfile в _links.avatar и identityImage.
 * identityImage для части пользователей отдаёт плейсхолдер — приоритет у ссылки из _links.
 */
function pickPullRequestAuthorAvatarUrl(createdBy, apiRoot) {
  if (!createdBy || typeof createdBy !== "object") {
    return "";
  }

  const links = createdBy._links ?? {};
  const avatarHref = normalizePlainText(
    links.avatar?.href ?? links.Avatar?.href ?? "",
  );
  const imageUrl = normalizePlainText(
    createdBy.imageUrl ?? createdBy.ImageUrl ?? "",
  );
  const raw = avatarHref || imageUrl;

  return resolveExtensionAssetUrl(apiRoot, raw);
}

function normalizeDescription(value) {
  return String(value ?? "")
    .replace(/\\n/g, "\n")
    .replace(/[ \t]+/g, " ")
    .trim();
}

function normalizeIsoDate(value) {
  if (typeof value !== "string" || !value.trim()) {
    return null;
  }

  const dotNetMatch = value.match(/\/Date\(([-+]?\d+)/i);

  if (dotNetMatch) {
    const timestamp = Number(dotNetMatch[1]);

    if (Number.isFinite(timestamp)) {
      return new Date(timestamp).toISOString();
    }
  }

  const date = new Date(value);

  if (Number.isNaN(date.getTime())) {
    return null;
  }

  return date.toISOString();
}

function buildPullRequestWebUrl(apiRoot, project, repo, pullRequestId, pr) {
  const fromLinks = pr?._links?.web?.href || pr?._links?.html?.href;

  if (typeof fromLinks === "string" && fromLinks.startsWith("http")) {
    return fromLinks;
  }

  const encProject = encodeURIComponent(project);
  const encRepo = encodeURIComponent(repo);
  return `${apiRoot}/${encProject}/_git/${encRepo}/pullrequest/${pullRequestId}`;
}

function getIdentityProperty(identity, key) {
  return normalizePlainText(identity?.properties?.[key]?.$value ?? "");
}

function firstNonEmpty(...values) {
  for (const value of values) {
    const normalized = normalizePlainText(value);

    if (normalized) {
      return normalized;
    }
  }

  return "";
}

function getDescriptorCandidates(entry) {
  if (typeof entry === "string") {
    const normalized = normalizePlainText(entry);
    return normalized ? [normalized] : [];
  }

  const candidates = [
    entry?.subjectDescriptor,
    entry?.descriptor,
    entry?.identifier,
    entry?.value,
    entry?.id,
  ]
    .map((value) => normalizePlainText(value))
    .filter(Boolean);

  return [...new Set(candidates)];
}

function getIdentityLookupQueryField(value) {
  const normalized = normalizePlainText(value);

  if (!normalized) {
    return null;
  }

  if (/^vss/i.test(normalized)) {
    return "subjectDescriptors";
  }

  if (/^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i.test(normalized)) {
    return "identityIds";
  }

  return "descriptors";
}

function mapIdentityGroup(identity) {
  const id = normalizePlainText(identity?.id);

  if (!id) {
    return null;
  }

  const name = firstNonEmpty(
    identity?.providerDisplayName,
    identity?.customDisplayName,
    getIdentityProperty(identity, "Account"),
    identity?.uniqueName,
    id,
  );

  return {
    id,
    name: name || id,
    uniqueName: normalizePlainText(identity?.uniqueName),
    description: getIdentityProperty(identity, "Description"),
    scopeName: getIdentityProperty(identity, "ScopeName"),
    scopeType: getIdentityProperty(identity, "ScopeType"),
    schemaClassName: getIdentityProperty(identity, "SchemaClassName"),
    securityGroupKind: getIdentityProperty(identity, "SecurityGroup"),
    descriptor: normalizePlainText(identity?.descriptor),
    isContainer: Boolean(identity?.isContainer),
    isActive: identity?.isActive !== false,
  };
}

function isIdentityGroup(group) {
  return Boolean(group?.id)
    && group.isContainer
    && (
      group.schemaClassName === "Group"
      || group.securityGroupKind === "SecurityGroup"
    );
}

function isLikelyReviewerGroup(group) {
  if (!isIdentityGroup(group)) {
    return false;
  }

  const uniqueName = group.uniqueName;

  return group.scopeType === "TeamProject"
    || uniqueName.startsWith("vstfs:///Classification/TeamProject/")
    || /\\/.test(group.name);
}

function sortIdentityGroups(groups) {
  return [...groups].sort((left, right) => {
    const byName = compareNamesWithNumbers(left.name, right.name);
    return byName || left.id.localeCompare(right.id);
  });
}

/**
 * Сравнение названий с учётом чисел в них: `kaspersky_green_50` выше `kaspersky_green_100`.
 *
 * @param {string} left
 * @param {string} right
 * @returns {number}
 */
export function compareNamesWithNumbers(left, right) {
  return String(left ?? "").localeCompare(String(right ?? ""), "ru", {
    sensitivity: "base",
    numeric: true,
  });
}

function dedupeIdentityGroups(groups) {
  const byId = new Map();

  for (const group of groups) {
    if (!group?.id) {
      continue;
    }

    const existing = byId.get(group.id);

    if (!existing || (!existing.description && group.description)) {
      byId.set(group.id, group);
    }
  }

  return [...byId.values()];
}

function membershipCacheKey(config, userId) {
  return [
    normalizeApiRoot(config.apiRoot),
    resolveApiVersion(config),
    String(userId),
  ].join("|");
}

/**
 * На части Azure DevOps Server endpoint identities чувствителен к пути/регистру.
 * Сначала пробуем рабочий для пользователя вариант `/_apis/identities`.
 *
 * @param {import("./ado-config.mjs").DEFAULT_ADO_CONFIG} config
 * @param {URLSearchParams} query
 */
async function adoFetchIdentitiesApi(config, query) {
  const suffix = query.toString();
  const candidates = [
    `_apis/identities?${suffix}`,
    `_apis/Identities?${suffix}`,
  ];
  let lastError = null;

  for (const path of candidates) {
    try {
      return await adoFetch(config, path);
    } catch (error) {
      lastError = error;
      const message = error instanceof Error ? error.message : String(error);

      if (!/\(404\)|\b404\b/.test(message)) {
        throw error;
      }
    }
  }

  throw lastError ?? new Error("Identities API: не удалось выполнить запрос.");
}

/**
 * @param {import("./ado-config.mjs").DEFAULT_ADO_CONFIG} config
 * @param {string} userId
 */
async function fetchIdentityMembershipDescriptors(config, userId) {
  const query = new URLSearchParams({
    identityIds: String(userId),
    queryMembership: "Expanded",
    "api-version": resolveApiVersion(config),
  });

  const data = await adoFetchIdentitiesApi(config, query);
  const identities = Array.isArray(data?.value) ? data.value : [];
  if (!identities.some((identity) => Array.isArray(identity?.memberOf))) {
    throw new Error("Azure DevOps не вернул список групп пользователя.");
  }

  const descriptors = new Set();

  for (const identity of identities) {
    const memberOf = Array.isArray(identity?.memberOf) ? identity.memberOf : [];

    for (const entry of memberOf) {
      const candidates = entry?.identityType && entry?.identifier
        ? [`${entry.identityType};${entry.identifier}`]
        : getDescriptorCandidates(entry);

      for (const descriptor of candidates) {
        descriptors.add(descriptor);
      }
    }
  }

  return [...descriptors];
}

/**
 * @param {import("./ado-config.mjs").DEFAULT_ADO_CONFIG} config
 * @param {string[]} descriptors
 */
async function resolveIdentityDescriptors(config, descriptors) {
  const resolved = [];
  const grouped = new Map();

  for (const descriptor of descriptors) {
    const field = getIdentityLookupQueryField(descriptor);

    if (!field) {
      continue;
    }

    if (!grouped.has(field)) {
      grouped.set(field, []);
    }

    grouped.get(field).push(descriptor);
  }

  for (const [field, values] of grouped.entries()) {
    // Длинные дескрипторы групп могут превысить лимит строки запроса IIS.
    const batchSize = field === "identityIds" ? IDENTITY_BATCH_SIZE : 10;
    for (let offset = 0; offset < values.length; offset += batchSize) {
      const batch = values.slice(offset, offset + batchSize);

      if (batch.length === 0) {
        continue;
      }

      let data = null;

      try {
        const query = new URLSearchParams({
          [field]: batch.join(","),
          queryMembership: "None",
          "api-version": resolveApiVersion(config),
        });

        data = await adoFetchIdentitiesApi(config, query);
      } catch (error) {
        const message = error instanceof Error ? error.message : String(error);

        if (!/\(404\)|\b404\b/.test(message)) {
          throw error;
        }

        const byIdentityIdsQuery = new URLSearchParams({
          identityIds: batch.join(","),
          queryMembership: "None",
          "api-version": resolveApiVersion(config),
        });

        try {
          data = await adoFetchIdentitiesApi(config, byIdentityIdsQuery);
        } catch (fallbackError) {
          const fallbackMessage = fallbackError instanceof Error
            ? fallbackError.message
            : String(fallbackError);
          throw new Error(`Identities resolve ${field}: ${fallbackMessage}`);
        }
      }

      const batchValues = Array.isArray(data?.value) ? data.value : [];
      resolved.push(...batchValues);
    }
  }

  return resolved;
}

function normalizeConfiguredGroupIds(config) {
  return Array.isArray(config.selectedGroupIds)
    ? config.selectedGroupIds.map((id) => normalizePlainText(id)).filter(Boolean)
    : [];
}

/**
 * Группы пользователя сохраняем отдельно от ручного выбора. Кэш должен
 * переживать остановки service worker и не вызывать обновление adoConfig.
 *
 * @param {import("./ado-config.mjs").DEFAULT_ADO_CONFIG} config
 * @param {string | null} [currentUserId]
 * @param {boolean} [forceRefresh]
 * @returns {Promise<{ groups: Array<{id: string, name: string}>, mode: "membership" | "cache" | "empty" | "error", error?: Error }>}
 */
export async function fetchMyReviewerGroupsWithDiagnostics(config, currentUserId = null, forceRefresh = false) {
  try {
    const userId = currentUserId || (await fetchConnectionIdentity(config)).id;
    const key = membershipCacheKey(config, userId);
    if (!forceRefresh) {
      const stored = await chrome.storage.local.get(REVIEWER_GROUPS_CACHE_KEY);
      const cached = stored[REVIEWER_GROUPS_CACHE_KEY];
      if (cached?.key === key && Array.isArray(cached.groups)
        && Date.now() - cached.updatedAt < REVIEWER_GROUPS_CACHE_TTL_MS) {
        return { groups: cached.groups, mode: "cache" };
      }
    }

    const descriptors = await fetchIdentityMembershipDescriptors(config, userId);
    const identities = await resolveIdentityDescriptors(config, descriptors);
    if (descriptors.length && !identities.length) {
      throw new Error("Azure DevOps не вернул данные о группах пользователя.");
    }

    const groups = sortIdentityGroups(
      dedupeIdentityGroups(
        identities
          .map((identity) => mapIdentityGroup(identity))
          .filter((group) => isLikelyReviewerGroup(group) && group.isActive),
      ),
    ).map(({ id, name }) => ({ id, name }));

    await chrome.storage.local.set({
      [REVIEWER_GROUPS_CACHE_KEY]: { key, groups, updatedAt: Date.now() },
    });
    return { groups, mode: groups.length ? "membership" : "empty" };
  } catch (error) {
    const err = error instanceof Error ? error : new Error(String(error));
    logAdoError("fetchMyReviewerGroupsWithDiagnostics", err);
    return { groups: [], mode: "error", error: err };
  }
}

function buildIdentitySearchTerms(filterValue) {
  const normalized = normalizePlainText(filterValue);

  if (!normalized) {
    return [];
  }

  const terms = [normalized];
  const tokens = normalized
    .split(/[^\p{L}\p{N}]+/u)
    .map((token) => token.trim())
    .filter((token) => token.length >= 2);

  if (tokens.length >= 2) {
    terms.push(tokens.slice(0, 2).join(" "));
    terms.push(tokens.slice(-2).join(" "));
  }

  for (const token of tokens) {
    terms.push(token);
  }

  return [...new Set(terms)];
}

function groupMatchesSearch(group, filterValue) {
  const normalized = normalizePlainText(filterValue).toLowerCase();

  if (!normalized) {
    return true;
  }

  const searchable = [
    group?.name,
    group?.description,
    group?.scopeName,
    group?.uniqueName,
    group?.id,
  ]
    .filter(Boolean)
    .join("\n")
    .toLowerCase();

  if (searchable.includes(normalized)) {
    return true;
  }

  const tokens = normalized
    .split(/[^\p{L}\p{N}]+/u)
    .map((token) => token.trim())
    .filter((token) => token.length >= 2);

  return tokens.length > 0 && tokens.every((token) => searchable.includes(token));
}

/**
 * Ручной поиск reviewer-групп через совместимый с on-prem `searchFilter=General`.
 *
 * @param {import("./ado-config.mjs").DEFAULT_ADO_CONFIG} config
 * @param {string} filterValue
 * @returns {Promise<{ groups: Array<{
 *   id: string,
 *   name: string,
 *   uniqueName: string,
 *   description: string,
 *   scopeName: string,
 *   scopeType: string,
 *   schemaClassName: string,
 *   securityGroupKind: string,
 *   descriptor: string,
 *   isContainer: boolean,
 *   isActive: boolean,
 * }>, mode: "search" | "empty" | "error", note?: string, error?: Error }>}
 */
export async function searchReviewerGroupsByName(config, filterValue) {
  const queryText = normalizePlainText(filterValue);

  if (!queryText) {
    return {
      groups: [],
      mode: "empty",
      note: "Введите часть имени группы и нажмите «Найти группы».",
    };
  }

  const searchTerms = buildIdentitySearchTerms(queryText);

  try {
    const batches = await Promise.all(
      searchTerms.map(async (term) => {
        const query = new URLSearchParams({
          searchFilter: "General",
          filterValue: term,
          queryMembership: "None",
          "api-version": resolveApiVersion(config),
        });

        const data = await adoFetchIdentitiesApi(config, query);
        return Array.isArray(data?.value) ? data.value : [];
      }),
    );

    const identities = batches.flat();
    const groups = sortIdentityGroups(
      dedupeIdentityGroups(
        identities
          .map((identity) => mapIdentityGroup(identity))
          .filter((group) => isLikelyReviewerGroup(group)),
      ),
    ).filter((group) => groupMatchesSearch(group, queryText));

    if (groups.length === 0) {
      return {
        groups: [],
        mode: "empty",
        note: "По этому запросу reviewer-группы не найдены.",
      };
    }

    return {
      groups,
      mode: "search"
    };
  } catch (error) {
    const err = error instanceof Error ? error : new Error(String(error));
    logAdoError("searchReviewerGroupsByName", err);
    return {
      groups: [],
      mode: "error",
      error: err,
    };
  }
}

/**
 * @param {import("./ado-config.mjs").DEFAULT_ADO_CONFIG} config
 * @param {string} myId
 * @returns {{ allowedReviewerIds: string[], matchedSectionTitle: string }}
 */
export function getExtensionReviewerContext(config, myId) {
  const currentUserId = String(myId);
  const selectedGroupIds = normalizeConfiguredGroupIds(config);

  if (selectedGroupIds.length > 0) {
    return {
      allowedReviewerIds: [currentUserId, ...selectedGroupIds],
      matchedSectionTitle: config.reviewerGroupMode === "auto" ? "Мои группы" : "Выбранные группы",
    };
  }

  return {
    allowedReviewerIds: [currentUserId],
    matchedSectionTitle: "Назначено мне",
  };
}

function reviewerHasNoVote(reviewer) {
  return Number(reviewer?.vote ?? 0) === 0;
}

/** ADO: 10 — Approved, 5 — Approved with suggestions. */
function reviewerHasApprovedVote(reviewer) {
  return Number(reviewer?.vote ?? 0) >= 5;
}

/**
 * Обязательные reviewer-группы на PR без финального апрува (vote < 5) с их id.
 * Опциональные группы (`isRequired !== true`) в черновик канала не попадают.
 *
 * @param {any} pullRequest
 * @returns {Array<{ id: string, name: string }>}
 */
export function listPendingReviewerGroups(pullRequest) {
  const reviewers = Array.isArray(pullRequest?.reviewers) ? pullRequest.reviewers : [];
  const byName = new Map();

  for (const reviewer of reviewers) {
    if (
      reviewer?.isContainer !== true
      || reviewer?.isRequired !== true
      || reviewerHasApprovedVote(reviewer)
    ) {
      continue;
    }

    const name = formatReviewerGroupName(reviewer);

    if (!name || byName.has(name)) {
      continue;
    }

    byName.set(name, {
      id: normalizePlainText(reviewer?.id ?? reviewer?.Id),
      name,
    });
  }

  return [...byName.values()].sort((left, right) => {
    return compareNamesWithNumbers(left.name, right.name);
  });
}

/**
 * Имена обязательных reviewer-групп на PR без финального апрува (vote < 5).
 * Опциональные группы (`isRequired !== true`) в черновик канала не попадают.
 *
 * @param {any} pullRequest
 * @returns {string[]}
 */
export function listPendingReviewerGroupNames(pullRequest) {
  return listPendingReviewerGroups(pullRequest).map((group) => group.name);
}

function formatReviewerGroupName(reviewer) {
  const raw = firstNonEmpty(reviewer?.displayName, reviewer?.uniqueName);
  const slash = raw.lastIndexOf("\\");

  return slash >= 0 ? raw.slice(slash + 1).trim() : raw;
}

/** ADO: -5 — Waiting for the author. */
function reviewerHasWaitingForAuthorVote(reviewer) {
  return Number(reviewer?.vote ?? 0) === -5;
}

/**
 * Люди (не группы) с vote Waiting for the author, кроме автора PR.
 *
 * @param {any} pullRequest
 * @returns {Array<{
 *   id: string,
 *   displayName: string,
 *   uniqueName: string,
 *   email: string,
 *   imUsername: string,
 * }>}
 */
export function listWaitingForAuthorReviewers(pullRequest) {
  const reviewers = Array.isArray(pullRequest?.reviewers) ? pullRequest.reviewers : [];
  const authorId = normalizePlainText(
    pullRequest?.createdBy?.id ?? pullRequest?.createdBy?.Id,
  );
  const byId = new Map();

  for (const reviewer of reviewers) {
    if (reviewer?.isContainer === true || !reviewerHasWaitingForAuthorVote(reviewer)) {
      continue;
    }

    const id = normalizePlainText(reviewer?.id);

    if (!id || id === authorId || byId.has(id)) {
      continue;
    }

    const email = pickAuthorEmail(reviewer);

    byId.set(id, {
      id,
      displayName: firstNonEmpty(reviewer?.displayName, reviewer?.uniqueName, id),
      uniqueName: normalizePlainText(reviewer?.uniqueName),
      email,
      imUsername: imUsernameFromEmail(email),
    });
  }

  return [...byId.values()].sort((left, right) => {
    const byName = compareNamesWithNumbers(left.displayName, right.displayName);
    return byName || left.id.localeCompare(right.id);
  });
}

/**
 * Добирает логин IM для Waiting for the author, если в uniqueName не было email.
 *
 * @param {import("./ado-config.mjs").DEFAULT_ADO_CONFIG} config
 * @param {Array<{ waitingForAuthorReviewers?: Array<{ id: string, email: string, imUsername: string, uniqueName: string }> }>} items
 */
export async function attachWaitingForAuthorImUsernames(config, items) {
  const people = [];

  for (const item of items) {
    if (!Array.isArray(item?.waitingForAuthorReviewers)) {
      continue;
    }

    people.push(
      ...item.waitingForAuthorReviewers.filter((person) => !person.imUsername),
    );
  }

  if (people.length === 0) {
    return;
  }

  await attachImUsernames(config, people);
}

function findReviewerById(reviewers, reviewerId) {
  return reviewers.find((reviewer) => String(reviewer?.id ?? "") === String(reviewerId));
}

/**
 * Выбранные reviewer-группы на PR, иначе пустой массив.
 *
 * @param {Array<any>} reviewers
 * @param {string[]} selectedGroupIds
 * @returns {Array<any>}
 */
function getSelectedGroupReviewers(reviewers, selectedGroupIds) {
  const groupIdSet = new Set(selectedGroupIds);

  if (groupIdSet.size === 0) {
    return [];
  }

  return reviewers.filter((reviewer) => groupIdSet.has(String(reviewer?.id ?? "")));
}

/**
 * Нужна ли реакция на Review.
 * Если на PR есть выбранные reviewer-группы — решают только их голоса:
 * апрув группы убирает карточку из ожидающих даже при личном `vote === 0`
 * (в ADO участника часто добавляют optional-ревьюером).
 * Иначе смотрим только голос текущего пользователя.
 *
 * @param {Array<any>} reviewers
 * @param {string} currentUserId
 * @param {string[]} selectedGroupIds
 */
function hasPendingAllowedReviewerVote(reviewers, currentUserId, selectedGroupIds) {
  const selectedGroupReviewers = getSelectedGroupReviewers(reviewers, selectedGroupIds);

  if (selectedGroupReviewers.length > 0) {
    return selectedGroupReviewers.some(reviewerHasNoVote);
  }

  return reviewers.some(
    (reviewer) => (
      String(reviewer?.id ?? "") === String(currentUserId)
      && reviewerHasNoVote(reviewer)
    ),
  );
}

/**
 * Уже одобрено «своими» ревьюерами: все выбранные группы на PR с vote >= 5,
 * иначе личный апрув текущего пользователя.
 *
 * @param {Array<any>} reviewers
 * @param {string} currentUserId
 * @param {string[]} selectedGroupIds
 */
function hasApprovedAllowedReviewerVote(reviewers, currentUserId, selectedGroupIds) {
  const selectedGroupReviewers = getSelectedGroupReviewers(reviewers, selectedGroupIds);

  if (selectedGroupReviewers.length > 0) {
    return selectedGroupReviewers.every(reviewerHasApprovedVote);
  }

  return reviewers.some(
    (reviewer) => (
      String(reviewer?.id ?? "") === String(currentUserId)
      && reviewerHasApprovedVote(reviewer)
    ),
  );
}

/**
 * Waiting for the author: личный vote === -5 (даже если группа ещё с vote === 0)
 * или все выбранные группы на PR уже с vote === -5.
 *
 * @param {Array<any>} reviewers
 * @param {string} currentUserId
 * @param {string[]} selectedGroupIds
 */
function hasWaitingForAuthorAllowedReviewerVote(reviewers, currentUserId, selectedGroupIds) {
  if (reviewerHasWaitingForAuthorVote(findReviewerById(reviewers, currentUserId))) {
    return true;
  }

  const selectedGroupReviewers = getSelectedGroupReviewers(reviewers, selectedGroupIds);

  if (selectedGroupReviewers.length > 0) {
    return selectedGroupReviewers.every(reviewerHasWaitingForAuthorVote);
  }

  return false;
}

/**
 * @param {import("./ado-config.mjs").DEFAULT_ADO_CONFIG} config
 * @param {Array<any>} pullRequests
 * @param {string} myId
 */
export async function filterPullRequestsForExtension(config, pullRequests, myId) {
  const { matchedSectionTitle } = getExtensionReviewerContext(config, myId);
  const selectedGroupIds = normalizeConfiguredGroupIds(config);
  const filtered = [];
  const waitingForAuthor = [];
  const approved = [];

  for (const pullRequest of pullRequests) {
    if (!isVisiblePullRequestForExtension(pullRequest)) {
      continue;
    }

    const reviewers = Array.isArray(pullRequest?.reviewers) ? pullRequest.reviewers : [];

    if (hasWaitingForAuthorAllowedReviewerVote(reviewers, myId, selectedGroupIds)) {
      waitingForAuthor.push(pullRequest);
      continue;
    }

    if (hasPendingAllowedReviewerVote(reviewers, myId, selectedGroupIds)) {
      filtered.push(pullRequest);
      continue;
    }

    if (hasApprovedAllowedReviewerVote(reviewers, myId, selectedGroupIds)) {
      approved.push(pullRequest);
    }
  }

  return { filtered, waitingForAuthor, approved, matchedSectionTitle };
}

function isVisiblePullRequestForExtension(pullRequest) {
  if (pullRequest?.isDraft === true) {
    return false;
  }

  return isActivePullRequestStatus(pullRequest?.status);
}

function isActivePullRequestStatus(status) {
  if (status === undefined || status === null) {
    return true;
  }

  if (typeof status === "number") {
    return status === 1;
  }

  return String(status).toLowerCase() === "active";
}

function normalizeTargetBranch(refName) {
  const raw = normalizePlainText(refName);

  if (!raw) {
    return "";
  }

  return raw.replace(/^refs\/heads\//i, "");
}

export function mapPullRequestToItem(pr, config) {
  const apiRoot = normalizeApiRoot(config.apiRoot);
  const project = config.project.trim();
  const repo = config.repositoryId.trim();
  const id = String(pr?.pullRequestId ?? "").trim();

  if (!id) {
    return null;
  }

  const title = normalizePlainText(pr?.title ?? "");
  const author = normalizePlainText(pr?.createdBy?.displayName ?? "");
  const avatarUrl = pickPullRequestAuthorAvatarUrl(pr?.createdBy, config.apiRoot);
  const createdAt = normalizeIsoDate(pr?.creationDate);
  const closedAt = normalizeIsoDate(pr?.closedDate);
  const status = normalizePullRequestStatus(pr?.status);
  const publishedFromDraftAt = normalizeIsoDate(pr?.publishedFromDraftAt);
  const updatedAt = pickLatestIsoDate(
    normalizeIsoDate(pr?.lastGroupCommentAt),
    normalizeIsoDate(pr?.lastWaitingForAuthorAt),
    normalizeIsoDate(pr?.lastCommitAt),
    publishedFromDraftAt,
    closedAt,
    createdAt,
  );
  const description = normalizeDescription(pr?.description ?? "");
  const url = buildPullRequestWebUrl(apiRoot, project, repo, id, pr);
  const targetBranch = normalizeTargetBranch(
    pr?.targetRefName ?? pr?.TargetRefName ?? "",
  );
  /** @type {string[] | null | undefined} */
  let blockingReasons;
  /** @type {string[] | null | undefined} */
  let optionalPolicyReasons;

  if (pr?.blockingReasons === null) {
    blockingReasons = null;
  } else if (Array.isArray(pr?.blockingReasons)) {
    blockingReasons = pr.blockingReasons
      .map((reason) => normalizePlainText(reason))
      .filter(Boolean);
  }

  if (pr?.optionalPolicyReasons === null) {
    optionalPolicyReasons = null;
  } else if (Array.isArray(pr?.optionalPolicyReasons)) {
    optionalPolicyReasons = pr.optionalPolicyReasons
      .map((reason) => normalizePlainText(reason))
      .filter(Boolean);
  }

  const rawConflictText = typeof pr?.conflictText === "string" ? pr.conflictText.trim() : "";
  const conflictText = rawConflictText || "";
  const isDraft = pr?.isDraft === true;

  if (!title || !url) {
    return null;
  }

  return {
    id,
    title,
    author,
    creatorId: normalizePlainText(pr?.createdBy?.id ?? pr?.createdBy?.Id),
    sourceCommitId: normalizePlainText(pr?.lastMergeSourceCommit?.commitId ?? pr?.lastMergeSourceCommit?.CommitId),
    avatarUrl,
    createdAt,
    updatedAt,
    status,
    lastCommitAt: normalizeIsoDate(pr?.lastCommitAt) || undefined,
    publishedFromDraftAt: publishedFromDraftAt || undefined,
    lastGroupCommentAt: normalizeIsoDate(pr?.lastGroupCommentAt) || undefined,
    lastWaitingForAuthorAt: normalizeIsoDate(pr?.lastWaitingForAuthorAt) || undefined,
    description,
    url,
    ...(closedAt ? { closedAt } : {}),
    ...(targetBranch ? { targetBranch } : {}),
    ...(isDraft ? { isDraft: true } : {}),
    ...(blockingReasons !== undefined ? { blockingReasons } : {}),
    ...(optionalPolicyReasons !== undefined ? { optionalPolicyReasons } : {}),
    ...(conflictText ? { conflictText } : {}),
    pendingReviewerGroupNames: listPendingReviewerGroupNames(pr),
    waitingForAuthorReviewers: listWaitingForAuthorReviewers(pr),
  };
}

/**
 * @param {unknown} status
 * @returns {"active" | "abandoned" | "completed" | "unknown"}
 */
function normalizePullRequestStatus(status) {
  if (status === undefined || status === null || status === "") {
    return "active";
  }

  if (typeof status === "number") {
    if (status === 1) {
      return "active";
    }

    if (status === 2) {
      return "abandoned";
    }

    if (status === 3) {
      return "completed";
    }

    return "unknown";
  }

  const normalized = String(status).toLowerCase();

  if (normalized === "active" || normalized === "abandoned" || normalized === "completed") {
    return normalized;
  }

  return "unknown";
}

function pickLatestIsoDate(...values) {
  let latest = null;
  let latestTimestamp = Number.NEGATIVE_INFINITY;

  for (const value of values) {
    if (!value) {
      continue;
    }

    const timestamp = Date.parse(value);

    if (!Number.isFinite(timestamp)) {
      continue;
    }

    if (timestamp > latestTimestamp) {
      latest = value;
      latestTimestamp = timestamp;
    }
  }

  return latest;
}

export { sortPullRequestsOldestFirst } from "./working-time.mjs";

/**
 * @param {import("./ado-config.mjs").DEFAULT_ADO_CONFIG} config
 */
export async function setReviewerVoteApprove(config, pullRequestId, reviewerId) {
  const project = encodeURIComponent(config.project.trim());
  const repo = encodeURIComponent(config.repositoryId.trim());
  const prId = encodeURIComponent(String(pullRequestId).trim());
  const revId = encodeURIComponent(String(reviewerId).trim());
  const apiVersion = encodeURIComponent(resolveApiVersion(config));

  const path = `${project}/_apis/git/repositories/${repo}/pullRequests/${prId}/reviewers/${revId}?api-version=${apiVersion}`;
  const body = JSON.stringify({
    vote: 10,
    id: reviewerId,
  });

  await adoFetch(config, path, {
    method: "PUT",
    body,
  });
}

export function logAdoError(context, error) {
  const message = error instanceof Error ? error.message : String(error);
  console.error(`[PR Notify] ${context}:`, message);
}
