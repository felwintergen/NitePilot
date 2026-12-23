import { randomUUID } from "node:crypto";
import { createServer } from "node:http";
import { constants as fsConstants } from "node:fs";
import { copyFile, open, mkdir, readFile, rename, rm, writeFile } from "node:fs/promises";
import { homedir } from "node:os";
import { join } from "node:path";
import { createCanvas, joinSession } from "@microsoft/copilot-sdk/extension";
import manifest from "./extension.json" with { type: "json" };

const extensionHome = process.env.COPILOT_HOME ?? join(homedir(), ".copilot");
const artifactsDirectory = join(extensionHome, "extensions", "my-work-dashboard", "artifacts");
let dataDirectory;
let dataPath;
let githubDataPath;
let repositoryDataPath;
let trackerDataPath;
let lockPath;
let dataDirectoryPromise = null;
let githubIdentityPromise = null;
const servers = new Map();
const branchCache = new Map();
const pendingCommits = new Map();
const pendingIssueUpdates = new Map();
const pendingIssueCreates = new Map();
const pendingPullRequests = new Map();
const validTypes = new Set(["task", "note", "issue", "pull_request"]);
const validPriorities = new Set(["low", "medium", "high"]);
const validStatuses = new Set(["open", "in_progress", "done"]);
const maxEditableFileSize = 250_000;
const maxPreviewImageSize = 1_000_000;
const binaryFileExtensions = new Set([
    "7z", "a", "aac", "avi", "bin", "bmp", "class", "dll", "doc", "docx", "eot", "exe",
    "gif", "gz", "ico", "jar", "jpeg", "jpg", "mp3", "mp4", "ogg", "otf", "pdf", "png",
    "ppt", "pptx", "rar", "so", "tar", "ttf", "wav", "webm", "webp", "woff", "woff2", "zip",
]);
const previewLifetimeMs = 10 * 60 * 1000;
const gitModeByGraphqlValue = new Map([
    [33188, "100644"],
    [33261, "100755"],
    [40960, "120000"],
    [57344, "160000"],
    [16384, "040000"],
]);

async function getGitHubIdentity() {
    if (!process.env.GH_TOKEN) {
        const error = new Error("Sign in with GitHub to use NitePilot.");
        error.statusCode = 401;
        throw error;
    }
    if (!githubIdentityPromise) {
        githubIdentityPromise = githubRest("GET", "/user").then((user) => {
            if (!user || !Number.isSafeInteger(user.id) || user.id <= 0 ||
                typeof user.login !== "string" || !user.login) {
                throw new Error("GitHub returned an invalid account identity.");
            }
            return { id: String(user.id), login: user.login };
        }).catch((error) => {
            githubIdentityPromise = null;
            throw error;
        });
    }
    return githubIdentityPromise;
}

async function migrateLegacyData(identity) {
    let legacyCache;
    try {
        legacyCache = JSON.parse(await readFile(join(artifactsDirectory, "github-items.json"), "utf8"));
    } catch (error) {
        if (error.code === "ENOENT") return;
        throw error;
    }
    if (legacyCache?.login !== identity.login) return;

    for (const name of ["items.json", "github-items.json", "github-repositories.json", "number-trackers.json"]) {
        try {
            await copyFile(join(artifactsDirectory, name), join(dataDirectory, name), fsConstants.COPYFILE_EXCL);
        } catch (error) {
            if (error.code !== "EEXIST" && error.code !== "ENOENT") throw error;
        }
    }
}

async function initializeDataDirectory() {
    const identity = await getGitHubIdentity();
    dataDirectory = join(artifactsDirectory, "accounts", identity.id);
    dataPath = join(dataDirectory, "items.json");
    githubDataPath = join(dataDirectory, "github-items.json");
    repositoryDataPath = join(dataDirectory, "github-repositories.json");
    trackerDataPath = join(dataDirectory, "number-trackers.json");
    lockPath = join(dataDirectory, "items.lock");
    await mkdir(dataDirectory, { recursive: true });
    await migrateLegacyData(identity);
}

async function ensureDataDirectory() {
    if (!dataDirectoryPromise) dataDirectoryPromise = initializeDataDirectory();
    try {
        await dataDirectoryPromise;
    } catch (error) {
        dataDirectoryPromise = null;
        throw error;
    }
}

async function readItems() {
    await ensureDataDirectory();
    try {
        const content = await readFile(dataPath, "utf8");
        const items = JSON.parse(content);
        if (!Array.isArray(items)) {
            throw new Error("Dashboard data must contain an array of items.");
        }
        return items;
    } catch (error) {
        if (error.code === "ENOENT") return [];
        throw error;
    }
}

async function readGitHubCache() {
    await ensureDataDirectory();
    try {
        const content = await readFile(githubDataPath, "utf8");
        const cache = JSON.parse(content);
        if (!cache || !Array.isArray(cache.items)) {
            throw new Error("GitHub dashboard cache has an invalid format.");
        }
        return cache;
    } catch (error) {
        if (error.code === "ENOENT") return { login: "", lastSynced: "", items: [] };
        throw error;
    }
}

async function listItems() {
    const [items, githubCache] = await Promise.all([readItems(), readGitHubCache()]);
    return [...items, ...githubCache.items];
}

async function githubGraphql(query, variables = {}) {
    const token = process.env.GH_TOKEN;
    if (!token) throw new Error("GitHub access was not approved for this extension.");
    const response = await fetch("https://api.github.com/graphql", {
        method: "POST",
        headers: {
            Accept: "application/vnd.github+json",
            Authorization: `Bearer ${token}`,
            "Content-Type": "application/json",
            "User-Agent": "Copilot-My-Work-Dashboard",
        },
        body: JSON.stringify({ query, variables }),
        signal: AbortSignal.timeout(20000),
    });
    const result = await response.json();
    if (!response.ok) {
        if (response.status === 401) {
            const error = new Error("GitHub authentication failed. Reconnect your GitHub account.");
            error.statusCode = 401;
            throw error;
        }
        throw new Error(result.message || `GitHub request failed (${response.status}).`);
    }
    if (Array.isArray(result.errors) && result.errors.length) {
        throw new Error(result.errors.map((error) => error.message).join("; "));
    }
    if (!result.data) throw new Error("GitHub returned an unexpected GraphQL response.");
    return result.data;
}

async function githubRest(method, path, body) {
    const token = process.env.GH_TOKEN;
    if (!token) throw new Error("GitHub access was not approved for this extension.");
    const response = await fetch(`https://api.github.com${path}`, {
        method,
        headers: {
            Accept: "application/vnd.github+json",
            Authorization: `Bearer ${token}`,
            "X-GitHub-Api-Version": "2022-11-28",
            "User-Agent": "Copilot-My-Work-Dashboard",
            ...(body ? { "Content-Type": "application/json" } : {}),
        },
        ...(body ? { body: JSON.stringify(body) } : {}),
        signal: AbortSignal.timeout(20000),
    });
    const text = await response.text();
    let result = null;
    if (text) {
        try {
            result = JSON.parse(text);
        } catch {
            throw new Error("GitHub returned an invalid response.");
        }
    }
    if (!response.ok) {
        if (response.status === 401) {
            const error = new Error("GitHub authentication failed. Reconnect your GitHub account.");
            error.statusCode = 401;
            throw error;
        }
        throw new Error(result?.message || `GitHub request failed (${response.status}).`);
    }
    return result;
}

function repositoryApiPath(repository, suffix) {
    if (typeof repository !== "string" || !/^[A-Za-z0-9_.-]+\/[A-Za-z0-9_.-]+$/.test(repository)) {
        throw new Error("Choose a valid repository.");
    }
    return `/repos/${repository.split("/").map(encodeURIComponent).join("/")}${suffix ? `/${suffix}` : ""}`;
}

async function syncGitHub() {
    const query = `query DashboardWork($issueQuery: String!, $pullRequestQuery: String!) {
      viewer { login }
      issues: search(query: $issueQuery, type: ISSUE, first: 100) {
        nodes {
          ... on Issue {
            id number title url body createdAt updatedAt
            repository { nameWithOwner }
            labels(first: 20) { nodes { name } }
          }
        }
      }
      pullRequests: search(query: $pullRequestQuery, type: ISSUE, first: 100) {
        nodes {
          ... on PullRequest {
            id number title url body createdAt updatedAt
            repository { nameWithOwner }
            labels(first: 20) { nodes { name } }
            reviewDecision isDraft mergeable
            headRefName baseRefName changedFiles additions deletions
            statusCheckRollup { state }
          }
        }
      }
    }`;
    const data = await githubGraphql(query, {
        issueQuery: "is:open is:issue assignee:@me",
        pullRequestQuery: "is:open is:pr (assignee:@me OR author:@me OR review-requested:@me)",
    });
    const login = data.viewer?.login;
    if (typeof login !== "string" || !login) {
        throw new Error("GitHub did not return an account name.");
    }
    if (!Array.isArray(data.issues?.nodes) || !Array.isArray(data.pullRequests?.nodes)) {
        throw new Error("GitHub returned an unexpected search response.");
    }
    const items = [...data.issues.nodes, ...data.pullRequests.nodes].map((entry) => {
        const repository = entry.repository?.nameWithOwner ?? "GitHub";
        const labels = Array.isArray(entry.labels?.nodes)
            ? entry.labels.nodes.map((label) => label.name).filter(Boolean)
            : [];
        const priority = labels.some((label) => /^(p0|p1|critical|urgent|high)$/i.test(label))
            ? "high"
            : labels.some((label) => /^(low|p3|p4)$/i.test(label)) ? "low" : "medium";
        const excerpt = typeof entry.body === "string" ? entry.body.trim().slice(0, 500) : "";
        const type = data.pullRequests.nodes.includes(entry) ? "pull_request" : "issue";
        return {
            id: `github-${entry.id}`,
            title: entry.title,
            type,
            priority,
            url: entry.url,
            notes: `${repository} #${entry.number}${excerpt ? ` · ${excerpt}` : ""}`,
            status: "open",
            source: "github",
            repository,
            number: entry.number,
            labels,
            ...(type === "pull_request" ? {
                pullRequest: {
                    reviewDecision: entry.reviewDecision ?? "REVIEW_REQUIRED",
                    isDraft: Boolean(entry.isDraft),
                    mergeable: entry.mergeable ?? "UNKNOWN",
                    head: entry.headRefName ?? "",
                    base: entry.baseRefName ?? "",
                    changedFiles: entry.changedFiles ?? 0,
                    additions: entry.additions ?? 0,
                    deletions: entry.deletions ?? 0,
                    checks: entry.statusCheckRollup?.state ?? "UNKNOWN",
                },
            } : {}),
            createdAt: entry.createdAt,
            updatedAt: entry.updatedAt,
        };
    });
    const cache = {
        login,
        lastSynced: new Date().toISOString(),
        items,
    };
    await withDataLock(async () => {
        const temporaryPath = `${githubDataPath}.${process.pid}.tmp`;
        await writeFile(temporaryPath, `${JSON.stringify(cache, null, 2)}\n`, "utf8");
        await rename(temporaryPath, githubDataPath);
    });
    return { login, lastSynced: cache.lastSynced, count: items.length };
}

async function readRepositoryCache() {
    await ensureDataDirectory();
    try {
        const content = await readFile(repositoryDataPath, "utf8");
        const cache = JSON.parse(content);
        if (!cache || !Array.isArray(cache.repositories) || !Array.isArray(cache.selected)) {
            throw new Error("GitHub repository cache has an invalid format.");
        }
        return cache;
    } catch (error) {
        if (error.code === "ENOENT") {
            return { lastFetched: "", repositories: [], selected: [] };
        }
        throw error;
    }
}

async function readTrackerStore() {
    await ensureDataDirectory();
    try {
        const content = await readFile(trackerDataPath, "utf8");
        const store = JSON.parse(content);
        if (!store || !Array.isArray(store.custom) || !Array.isArray(store.activity) ||
            !Array.isArray(store.repositories)) {
            throw new Error("Number tracker data has an invalid format.");
        }
        return store;
    } catch (error) {
        if (error.code === "ENOENT") return { custom: [], activity: [], repositories: [], updatedAt: "" };
        throw error;
    }
}

async function updateTrackerStore(update) {
    return withDataLock(async () => {
        const store = await readTrackerStore();
        const result = await update(store);
        const temporaryPath = `${trackerDataPath}.${process.pid}.tmp`;
        await writeFile(temporaryPath, `${JSON.stringify(store, null, 2)}\n`, "utf8");
        await rename(temporaryPath, trackerDataPath);
        return result;
    });
}

function validateCustomTracker(input) {
    if (!input || typeof input !== "object" || Array.isArray(input)) {
        throw new Error("Provide a number tracker.");
    }
    const name = typeof input.name === "string" ? input.name.trim() : "";
    if (!name || name.length > 80) throw new Error("Tracker name must contain 1 to 80 characters.");
    if ((typeof input.value !== "number" && typeof input.value !== "string") ||
        (typeof input.value === "string" && !input.value.trim())) {
        throw new Error("Tracker value must be a finite number within the supported range.");
    }
    const value = Number(input.value);
    if (!Number.isFinite(value) || Math.abs(value) > 1_000_000_000_000) {
        throw new Error("Tracker value must be a finite number within the supported range.");
    }
    let target = null;
    if (input.target !== "" && input.target !== null && typeof input.target !== "undefined") {
        if (typeof input.target !== "number" && typeof input.target !== "string") {
            throw new Error("Tracker target must be a finite number within the supported range.");
        }
        target = Number(input.target);
        if (!Number.isFinite(target) || Math.abs(target) > 1_000_000_000_000) {
            throw new Error("Tracker target must be a finite number within the supported range.");
        }
    }
    const unit = typeof input.unit === "string" ? input.unit.trim() : "";
    if (unit.length > 20) throw new Error("Tracker unit must be 20 characters or fewer.");
    return { name, value, target, unit };
}

async function addCustomTracker(input) {
    const tracker = validateCustomTracker(input);
    return updateTrackerStore((store) => {
        if (store.custom.length >= 100) throw new Error("You can keep up to 100 custom counters.");
        const created = { id: randomUUID(), ...tracker, updatedAt: new Date().toISOString() };
        store.custom.unshift(created);
        return created;
    });
}

async function updateCustomTracker(id, input) {
    const tracker = validateCustomTracker(input);
    return updateTrackerStore((store) => {
        const existing = store.custom.find((entry) => entry.id === id);
        if (!existing) throw new Error("Number tracker not found.");
        Object.assign(existing, tracker, { updatedAt: new Date().toISOString() });
        return existing;
    });
}

async function removeCustomTracker(id) {
    return updateTrackerStore((store) => {
        const remaining = store.custom.filter((entry) => entry.id !== id);
        if (remaining.length === store.custom.length) throw new Error("Number tracker not found.");
        store.custom = remaining;
        return { removed: id };
    });
}

async function getNumberTrackerData() {
    const [items, repositories, store] = await Promise.all([
        listItems(),
        readRepositoryCache(),
        readTrackerStore(),
    ]);
    const byStatus = { open: 0, in_progress: 0, done: 0 };
    const byType = { task: 0, note: 0, issue: 0, pull_request: 0 };
    const byPriority = { low: 0, medium: 0, high: 0 };
    for (const item of items) {
        byStatus[item.status] = (byStatus[item.status] ?? 0) + 1;
        byType[item.type] = (byType[item.type] ?? 0) + 1;
        byPriority[item.priority] = (byPriority[item.priority] ?? 0) + 1;
    }
    return {
        counts: { total: items.length, byStatus, byType, byPriority },
        selectedRepositories: repositories.selected,
        activity: store.activity.filter((entry) => entry.scope === repositories.selected.slice().sort().join(",")),
        repositoryMetrics: store.repositories.filter((entry) => repositories.selected.includes(entry.repository)),
        custom: store.custom,
        updatedAt: store.updatedAt,
    };
}

async function refreshGitHubTrackers() {
    const repositoryCache = await readRepositoryCache();
    if (!repositoryCache.selected.length) throw new Error("Select at least one repository to refresh GitHub trackers.");
    const current = new Date();
    const periods = Array.from({ length: 3 }, (_, index) => {
        const monthDate = new Date(Date.UTC(current.getUTCFullYear(), current.getUTCMonth() - index, 1));
        return monthDate.toISOString().slice(0, 7);
    }).reverse();
    const periodCounts = new Map(periods.map((period) => [
        period,
        { period, commits: 0, issues: 0, pullRequests: 0, repositories: repositoryCache.selected.length, truncated: false },
    ]));
    const metrics = [];
    for (let offset = 0; offset < repositoryCache.selected.length; offset += 4) {
        const batch = repositoryCache.selected.slice(offset, offset + 4);
        const batchResults = await Promise.all(batch.map(async (repository) => {
            const repoDetails = await githubRest("GET", repositoryApiPath(repository, ""));
            const events = [];
            let eventsTruncated = false;
            for (let page = 1; page <= 3; page += 1) {
                const result = await githubRest("GET", repositoryApiPath(repository, `events?per_page=100&page=${page}`));
                if (!Array.isArray(result)) throw new Error(`GitHub returned an unexpected activity response for ${repository}.`);
                events.push(...result);
                if (page === 3 && result.length === 100) eventsTruncated = true;
                if (result.length < 100) break;
            }
            return { repository, repoDetails, events, eventsTruncated };
        }));
        for (const { repository, repoDetails, events, eventsTruncated } of batchResults) {
            metrics.push({
                repository,
                stars: repoDetails.stargazers_count ?? 0,
                forks: repoDetails.forks_count ?? 0,
                openIssues: repoDetails.open_issues_count ?? 0,
                watchers: repoDetails.subscribers_count ?? 0,
                language: repoDetails.language ?? "",
                updatedAt: repoDetails.updated_at ?? "",
            });
            if (eventsTruncated) {
                for (const counts of periodCounts.values()) counts.truncated = true;
            }
            for (const event of events) {
                const period = typeof event.created_at === "string" ? event.created_at.slice(0, 7) : "";
                const counts = periodCounts.get(period);
                if (!counts) continue;
                if (event.type === "PushEvent") counts.commits += Number(event.payload?.size) || 0;
                if (event.type === "IssuesEvent" && event.payload?.action === "opened") counts.issues += 1;
                if (event.type === "PullRequestEvent" && event.payload?.action === "opened") counts.pullRequests += 1;
            }
        }
    }
    const activity = [...periodCounts.values()];
    const updatedAt = new Date().toISOString();
    const scope = repositoryCache.selected.slice().sort().join(",");
    await updateTrackerStore((store) => {
        store.activity = activity.map((entry) => ({ ...entry, scope, updatedAt }));
        store.repositories = metrics;
        store.updatedAt = updatedAt;
        return { activity: store.activity, repositories: store.repositories, updatedAt };
    });
    return getNumberTrackerData();
}

async function getRepositoryBranches(repository, forceRefresh = false) {
    const cache = await readRepositoryCache();
    if (!cache.selected.includes(repository)) {
        throw new Error("Select this repository before browsing its branches.");
    }
    const cached = branchCache.get(repository);
    if (!forceRefresh && cached && Date.now() - cached.fetchedAt < 60_000) {
        return cached.branches;
    }
    const branches = [];
    for (let page = 1; ; page += 1) {
        const result = await githubRest(
            "GET",
            repositoryApiPath(repository, `branches?per_page=100&page=${page}`),
        );
        if (!Array.isArray(result)) throw new Error("GitHub returned an unexpected branch list.");
        branches.push(...result.map((branch) => ({
            name: branch.name,
            sha: branch.commit?.sha,
            protected: Boolean(branch.protected),
        })));
        if (result.length < 100) break;
    }
    branchCache.set(repository, { fetchedAt: Date.now(), branches });
    return branches;
}

async function loadRepositories() {
    const query = `query DashboardRepositories($after: String) {
      viewer {
        repositories(
          first: 100,
          after: $after,
          affiliations: [OWNER, COLLABORATOR, ORGANIZATION_MEMBER],
          orderBy: { field: UPDATED_AT, direction: DESC }
        ) {
          nodes {
            nameWithOwner
            isPrivate
            defaultBranchRef { name }
          }
          pageInfo { hasNextPage endCursor }
        }
      }
    }`;
    const repositories = [];
    let after = null;
    let hasNextPage = true;
    const cursors = new Set();
    while (hasNextPage) {
        const data = await githubGraphql(query, { after });
        const connection = data.viewer?.repositories;
        if (!Array.isArray(connection?.nodes) || !connection.pageInfo) {
            throw new Error("GitHub returned an unexpected repository list.");
        }
        repositories.push(...connection.nodes.map((repo) => ({
            name: repo.nameWithOwner,
            isPrivate: Boolean(repo.isPrivate),
            defaultBranch: repo.defaultBranchRef?.name ?? "",
        })));
        hasNextPage = Boolean(connection.pageInfo.hasNextPage);
        after = connection.pageInfo.endCursor;
        if (hasNextPage && (!after || cursors.has(after))) {
            throw new Error("GitHub repository pagination is incomplete.");
        }
        if (after) cursors.add(after);
    }

    return withDataLock(async () => {
        const current = await readRepositoryCache();
        const available = new Set(repositories.map((repo) => repo.name));
        const cache = {
            lastFetched: new Date().toISOString(),
            repositories,
            selected: current.selected.filter((name) => available.has(name)),
        };
        const temporaryPath = `${repositoryDataPath}.${process.pid}.tmp`;
        await writeFile(temporaryPath, `${JSON.stringify(cache, null, 2)}\n`, "utf8");
        await rename(temporaryPath, repositoryDataPath);
        return cache;
    });
}

async function saveRepositorySelection(names) {
    if (!Array.isArray(names) || names.some((name) => typeof name !== "string")) {
        throw new Error("Choose one or more valid repositories.");
    }
    return withDataLock(async () => {
        const cache = await readRepositoryCache();
        const available = new Set(cache.repositories.map((repo) => repo.name));
        const selected = [...new Set(names)];
        if (selected.some((name) => !available.has(name))) {
            throw new Error("Refresh repositories before selecting them.");
        }
        cache.selected = selected;
        const temporaryPath = `${repositoryDataPath}.${process.pid}.tmp`;
        await writeFile(temporaryPath, `${JSON.stringify(cache, null, 2)}\n`, "utf8");
        await rename(temporaryPath, repositoryDataPath);
        return cache;
    });
}

async function getRepositoryFiles(repositoryName, path = "", requestedBranch = "") {
    if (typeof repositoryName !== "string" || !/^[A-Za-z0-9_.-]+\/[A-Za-z0-9_.-]+$/.test(repositoryName)) {
        throw new Error("Choose a valid repository.");
    }
    if (typeof path !== "string" || path.length > 2000 ||
        (path && path.split("/").some((part) => !part || part === "." || part === ".." || part.includes("\0")))) {
        throw new Error("Choose a valid repository path.");
    }
    const cache = await readRepositoryCache();
    if (!cache.selected.includes(repositoryName)) {
        throw new Error("Select this repository before browsing its files.");
    }
    const repository = cache.repositories.find((repo) => repo.name === repositoryName);
    if (!repository || !repository.defaultBranch) {
        throw new Error("This repository has no default branch to browse.");
    }
    const branch = requestedBranch || repository.defaultBranch;
    const branches = await getRepositoryBranches(repositoryName);
    if (!branches.some((entry) => entry.name === branch)) {
        throw new Error("Choose a branch in the selected repository.");
    }
    const [owner, name] = repositoryName.split("/");
    const expression = `${branch}:${path}`;
    const query = `query RepositoryFiles($owner: String!, $name: String!, $expression: String!) {
      repository(owner: $owner, name: $name) {
        nameWithOwner
        object(expression: $expression) {
          ... on Tree {
            entries {
              name
              path
              type
              mode
              object { ... on Blob { byteSize } }
            }
          }
        }
      }
    }`;
    const data = await githubGraphql(query, { owner, name, expression });
    const tree = data.repository?.object;
    if (!data.repository) throw new Error("Repository is no longer accessible.");
    if (!tree || !Array.isArray(tree.entries)) throw new Error("Folder not found in the selected repository.");
    return {
        repository: data.repository.nameWithOwner,
        defaultBranch: branch,
        branch,
        path,
        entries: tree.entries.map((entry) => ({
            name: entry.name,
            path: entry.path,
            type: entry.type,
            mode: gitModeByGraphqlValue.get(entry.mode) ?? String(entry.mode),
            size: entry.object?.byteSize ?? null,
        })),
    };
}

async function getRepositoryFile(repository, path, branch) {
    if (typeof path !== "string" || !path || path.length > 2000 ||
        path.split("/").some((part) => !part || part === "." || part === ".." || part.includes("\0"))) {
        throw new Error("Choose a valid file path.");
    }
    const branches = await getRepositoryBranches(repository);
    if (!branches.some((entry) => entry.name === branch)) {
        throw new Error("Choose a branch in the selected repository.");
    }
    const [owner, name] = repository.split("/");
    const query = `query ReadRepositoryFile($owner: String!, $name: String!, $expression: String!) {
      repository(owner: $owner, name: $name) {
        nameWithOwner
        object(expression: $expression) {
          ... on Blob { oid text isBinary byteSize }
        }
      }
    }`;
    const data = await githubGraphql(query, { owner, name, expression: `${branch}:${path}` });
    if (!data.repository) throw new Error("Repository is no longer accessible.");
    const blob = data.repository.object;
    if (!blob) return null;
    if (!blob.oid || typeof blob.text !== "string") {
        throw new Error("This path is not a readable text file.");
    }
    if (blob.isBinary) throw new Error("Binary files cannot be opened in the editor.");
    if (blob.byteSize > maxEditableFileSize) {
        throw new Error(`Files larger than ${maxEditableFileSize.toLocaleString()} bytes are not supported.`);
    }
    const parentPath = path.split("/").slice(0, -1).join("/");
    const parent = await getRepositoryFiles(repository, parentPath, branch);
    const entry = parent.entries.find((candidate) => candidate.path === path && candidate.type === "blob");
    if (!entry || !["100644", "100755"].includes(entry.mode)) {
        throw new Error("This file type cannot be edited in the dashboard.");
    }
    return {
        repository,
        path,
        branch,
        sha: blob.oid,
        mode: entry.mode,
        content: blob.text,
    };
}

async function getRepositoryPreview(repository, path, branch) {
    if (typeof path !== "string" || !path || path.length > 2000 ||
        path.split("/").some((part) => !part || part === "." || part === ".." || part.includes("\0"))) {
        throw new Error("Choose a valid file path.");
    }
    const extension = path.split(".").pop().toLowerCase();
    const imageTypes = { png: "image/png", jpg: "image/jpeg", jpeg: "image/jpeg", gif: "image/gif", webp: "image/webp" };
    const mimeType = imageTypes[extension];
    if (mimeType) {
        const branches = await getRepositoryBranches(repository);
        if (!branches.some((entry) => entry.name === branch)) {
            throw new Error("Choose a branch in the selected repository.");
        }
        const encodedPath = path.split("/").map(encodeURIComponent).join("/");
        const file = await githubRest(
            "GET",
            repositoryApiPath(repository, `contents/${encodedPath}?ref=${encodeURIComponent(branch)}`),
        );
        if (!file || file.type !== "file" || typeof file.content !== "string") {
            throw new Error("GitHub did not return this image file.");
        }
        if (file.size > maxPreviewImageSize) {
            throw new Error(`Images larger than ${maxPreviewImageSize.toLocaleString()} bytes are not supported.`);
        }
        const base64 = file.content.replace(/\s/g, "");
        return {
            kind: "image",
            repository,
            path,
            branch,
            mimeType,
            dataUrl: `data:${mimeType};base64,${base64}`,
        };
    }
    const file = await getRepositoryFile(repository, path, branch);
    if (!file) return null;
    return { kind: "text", ...file };
}

async function searchRepository(repository, query, mode = "content", requestedBranch = "") {
    const cache = await readRepositoryCache();
    if (!cache.selected.includes(repository)) throw new Error("Select this repository before searching it.");
    if (typeof query !== "string" || query.trim().length < 2 || query.length > 200) {
        throw new Error("Search text must contain 2 to 200 characters.");
    }
    if (mode !== "content" && mode !== "filename") throw new Error("Choose content or filename search.");
    const branch = requestedBranch || cache.repositories.find((entry) => entry.name === repository)?.defaultBranch;
    const branches = await getRepositoryBranches(repository);
    const selectedBranch = branches.find((entry) => entry.name === branch);
    if (!selectedBranch) throw new Error("Choose a branch in the selected repository.");
    const tree = await githubRest(
        "GET",
        repositoryApiPath(repository, `git/trees/${encodeURIComponent(selectedBranch.sha)}?recursive=1`),
    );
    if (!Array.isArray(tree?.tree)) throw new Error("GitHub returned an unexpected repository tree.");
    const needle = query.trim().toLocaleLowerCase();
    const files = tree.tree.filter((entry) => entry.type === "blob");
    let matches;
    let totalMatches = 0;
    let scannedFiles = 0;
    let truncated = Boolean(tree.truncated);
    if (mode === "filename") {
        matches = files
            .filter((entry) => entry.path.toLocaleLowerCase().includes(needle))
            .slice(0, 50)
            .map((entry) => ({ path: entry.path, name: entry.path.split("/").pop(), sha: entry.sha }));
        totalMatches = files.filter((entry) => entry.path.toLocaleLowerCase().includes(needle)).length;
        truncated ||= totalMatches > matches.length;
    } else {
        const scanLimit = 200;
        const candidates = files.filter((entry) => {
            const extension = entry.path.split(".").pop().toLowerCase();
            return typeof entry.size === "number" && entry.size <= maxEditableFileSize &&
                !binaryFileExtensions.has(extension);
        });
        const scan = candidates.slice(0, scanLimit);
        matches = [];
        for (let offset = 0; offset < scan.length; offset += 10) {
            const batch = await Promise.all(scan.slice(offset, offset + 10).map(async (entry) => {
                const blob = await githubRest("GET", repositoryApiPath(repository, `git/blobs/${encodeURIComponent(entry.sha)}`));
                if (blob?.encoding !== "base64" || typeof blob.content !== "string") {
                    throw new Error(`GitHub did not return readable text for "${entry.path}".`);
                }
                const content = Buffer.from(blob.content, "base64").toString("utf8");
                const index = content.toLocaleLowerCase().indexOf(needle);
                if (index < 0) return null;
                const snippetStart = Math.max(0, index - 60);
                return {
                    path: entry.path,
                    name: entry.path.split("/").pop(),
                    sha: entry.sha,
                    snippet: content.slice(snippetStart, snippetStart + 180).replace(/\s+/g, " ").trim(),
                };
            }));
            scannedFiles += batch.length;
            matches.push(...batch.filter(Boolean));
        }
        truncated ||= candidates.length > scan.length;
        totalMatches = matches.length;
        truncated ||= totalMatches > 50;
        matches = matches.slice(0, 50);
    }
    return {
        repository,
        branch: selectedBranch.name,
        query: query.trim(),
        mode,
        total: totalMatches,
        scannedFiles,
        truncated: truncated || (mode === "content" && matches.length > 50),
        results: matches.map((entry) => ({ ...entry, branch: selectedBranch.name })),
    };
}

async function getCommitHistory(repository, branch, limit = 30) {
    const branches = await getRepositoryBranches(repository);
    if (!branches.some((entry) => entry.name === branch)) throw new Error("Choose a branch in the selected repository.");
    const boundedLimit = Math.min(50, Math.max(1, Number(limit) || 30));
    const commits = await githubRest(
        "GET",
        repositoryApiPath(repository, `commits?sha=${encodeURIComponent(branch)}&per_page=${boundedLimit}`),
    );
    if (!Array.isArray(commits)) throw new Error("GitHub returned an unexpected commit history.");
    return commits.map((commit) => ({
        sha: commit.sha,
        message: String(commit.commit?.message ?? "").split("\n")[0],
        author: commit.commit?.author?.name ?? commit.author?.login ?? "Unknown author",
        date: commit.commit?.author?.date ?? "",
        url: commit.html_url,
    }));
}

async function compareBranches(repository, base, head) {
    const branches = await getRepositoryBranches(repository);
    if (!branches.some((entry) => entry.name === base) || !branches.some((entry) => entry.name === head)) {
        throw new Error("Choose existing branches in the selected repository.");
    }
    if (base === head) throw new Error("Choose two different branches to compare.");
    const result = await githubRest(
        "GET",
        repositoryApiPath(repository, `compare/${encodeURIComponent(base)}...${encodeURIComponent(head)}`),
    );
    if (!Array.isArray(result.files) || !Array.isArray(result.commits)) {
        throw new Error("GitHub returned an incomplete branch comparison.");
    }
    let remainingPatchChars = 500_000;
    const files = result.files.slice(0, 50).map((file) => {
        const sourcePatch = typeof file.patch === "string" ? file.patch : "";
        const allowed = Math.max(0, Math.min(60_000, remainingPatchChars));
        const patch = sourcePatch.slice(0, allowed);
        remainingPatchChars -= patch.length;
        return {
            path: file.filename,
            status: file.status,
            additions: file.additions,
            deletions: file.deletions,
            patch,
            patchTruncated: sourcePatch.length > patch.length,
        };
    });
    return {
        repository,
        base,
        head,
        status: result.status,
        aheadBy: result.ahead_by,
        behindBy: result.behind_by,
        commits: result.commits.slice(0, 50).map((commit) => ({
            sha: commit.sha,
            message: String(commit.commit?.message ?? "").split("\n")[0],
            url: commit.html_url,
        })),
        files,
        filesTruncated: result.files.length > 50,
    };
}

async function getPullRequestDetails(repository, number) {
    if (!Number.isSafeInteger(number) || number < 1) throw new Error("Choose a valid pull request number.");
    const item = await findSyncedIssue(repository, number);
    if (item.type !== "pull_request") throw new Error("Choose a synced pull request.");
    const path = repositoryApiPath(repository, `pulls/${number}`);
    const pull = await githubRest("GET", path);
    const [reviews, checks, status] = await Promise.all([
        githubRest("GET", `${path}/reviews?per_page=100`),
        githubRest("GET", repositoryApiPath(repository, `commits/${encodeURIComponent(pull.head?.sha ?? "")}/check-runs?per_page=100`)),
        githubRest("GET", repositoryApiPath(repository, `commits/${encodeURIComponent(pull.head?.sha ?? "")}/status`)),
    ]);
    if (!Array.isArray(reviews) || !Array.isArray(checks?.check_runs)) {
        throw new Error("GitHub returned incomplete pull request review or check data.");
    }
    return {
        repository,
        number,
        title: pull.title,
        url: pull.html_url,
        state: pull.state,
        draft: Boolean(pull.draft),
        merged: Boolean(pull.merged),
        mergeable: pull.mergeable,
        base: pull.base?.ref,
        head: pull.head?.ref,
        changedFiles: pull.changed_files,
        additions: pull.additions,
        deletions: pull.deletions,
        reviews: reviews.slice(-30).map((review) => ({
            user: review.user?.login ?? "Unknown",
            state: review.state,
            submittedAt: review.submitted_at ?? "",
        })),
        checks: checks.check_runs.slice(0, 50).map((check) => ({
            name: check.name,
            status: check.status,
            conclusion: check.conclusion,
        })),
        combinedStatus: status?.state ?? "unknown",
    };
}

async function getIssueCreationOptions(repository) {
    const cache = await readRepositoryCache();
    if (!cache.selected.includes(repository)) throw new Error("Select this repository first.");
    const [assignees, milestones] = await Promise.all([
        githubRest("GET", repositoryApiPath(repository, "assignees?per_page=100")),
        githubRest("GET", repositoryApiPath(repository, "milestones?state=open&per_page=100")),
    ]);
    if (!Array.isArray(assignees) || !Array.isArray(milestones)) {
        throw new Error("GitHub returned incomplete issue creation options.");
    }
    return {
        assignees: assignees.map((entry) => ({ login: entry.login, name: entry.name ?? entry.login })),
        milestones: milestones.map((entry) => ({ number: entry.number, title: entry.title, dueOn: entry.due_on })),
    };
}

function validateBranchName(name) {
    if (typeof name !== "string" || name.length > 200 ||
        !/^[A-Za-z0-9][A-Za-z0-9._/-]*$/.test(name) ||
        name.split("/").some((part) => !part || part === "." || part === ".." || part.endsWith(".lock"))) {
        throw new Error("Enter a valid branch name.");
    }
}

async function previewFileCommit(input) {
    if (!input || typeof input !== "object" || Array.isArray(input)) {
        throw new Error("Provide file changes to preview.");
    }
    const repository = input?.repository;
    const commitMessage = typeof input?.commitMessage === "string" ? input.commitMessage.trim() : "";
    const changes = Array.isArray(input.changes)
        ? input.changes
        : [{ path: input.path, content: input.content, mode: input.mode, baseSha: input.baseSha }];
    const cache = await readRepositoryCache();
    if (!cache.selected.includes(repository)) throw new Error("Select this repository before editing files.");
    if (!Array.isArray(changes) || changes.length < 1 || changes.length > 20) {
        throw new Error("Stage between 1 and 20 file changes.");
    }
    if (commitMessage.length < 1 || commitMessage.length > 200) {
        throw new Error("Commit message must contain 1 to 200 characters.");
    }
    const paths = new Set();
    let totalBytes = 0;
    for (const change of changes) {
        if (!change || typeof change !== "object" || Array.isArray(change) ||
            typeof change.path !== "string" || !change.path || change.path.length > 2000 ||
            change.path.split("/").some((part) => !part || part === "." || part === ".." || part.includes("\0"))) {
            throw new Error("Every staged file must have a valid repository path.");
        }
        if (paths.has(change.path)) throw new Error(`File "${change.path}" is staged more than once.`);
        paths.add(change.path);
        if (typeof change.content !== "string" || Buffer.byteLength(change.content, "utf8") > maxEditableFileSize) {
            throw new Error(`Each file must be ${maxEditableFileSize.toLocaleString()} bytes or fewer.`);
        }
        totalBytes += Buffer.byteLength(change.content, "utf8");
        if (totalBytes > 1_000_000) throw new Error("Combined staged content must be 1,000,000 bytes or fewer.");
        if (change.mode !== "create" && change.mode !== "edit") throw new Error("Choose create or edit for each staged file.");
        if (change.mode === "edit" && typeof change.baseSha !== "string") {
            throw new Error(`Reload "${change.path}" before staging it.`);
        }
    }

    const branches = await getRepositoryBranches(repository, true);
    const creatingBranch = typeof input.newBranchName === "string" && input.newBranchName.trim().length > 0;
    const baseBranch = creatingBranch ? input.baseBranch : input.branch;
    if (typeof baseBranch !== "string" || !branches.some((branch) => branch.name === baseBranch)) {
        throw new Error("Choose an existing base branch in this repository.");
    }
    let targetBranch = baseBranch;
    if (creatingBranch) {
        targetBranch = input.newBranchName.trim();
        validateBranchName(targetBranch);
        if (branches.some((branch) => branch.name === targetBranch)) {
            throw new Error("That branch already exists. Select it instead of creating it.");
        }
    }
    const base = branches.find((branch) => branch.name === baseBranch);
    const preparedChanges = [];
    for (const change of changes) {
        const existing = await getRepositoryFile(repository, change.path, baseBranch);
        if (change.mode === "create" && existing) {
            throw new Error(`"${change.path}" already exists on the selected base branch.`);
        }
        if (change.mode === "edit" && !existing) {
            throw new Error(`"${change.path}" no longer exists on the selected branch.`);
        }
        if (change.mode === "edit" && existing.sha !== change.baseSha) {
            throw new Error(`"${change.path}" changed since you opened it. Reload it and review the new diff.`);
        }
        if (change.mode === "edit" && existing.content === change.content) {
            throw new Error(`There are no changes in "${change.path}".`);
        }
        preparedChanges.push({
            path: change.path,
            mode: change.mode,
            fileMode: change.mode === "edit" ? existing.mode : "100644",
            baseSha: existing?.sha ?? null,
            oldContent: existing?.content ?? "",
            content: change.content,
        });
    }
    const latestBranches = await getRepositoryBranches(repository, true);
    const latestBase = latestBranches.find((branch) => branch.name === baseBranch);
    if (!latestBase || latestBase.sha !== base.sha) {
        throw new Error("The base branch changed while preparing this diff. Reload and review it again.");
    }
    const confirmationId = randomUUID();
    const preview = {
        repository,
        changes: preparedChanges,
        targetBranch,
        baseBranch,
        baseCommitSha: base.sha,
        createsBranch: creatingBranch,
        commitMessage,
        createdAt: Date.now(),
    };
    pendingCommits.set(confirmationId, preview);
    return {
        confirmationId,
        repository,
        changes: preparedChanges,
        branch: targetBranch,
        baseBranch,
        createsBranch: creatingBranch,
        commitMessage,
    };
}

async function commitFileChange(confirmationId) {
    const preview = pendingCommits.get(confirmationId);
    pendingCommits.delete(confirmationId);
    if (!preview || Date.now() - preview.createdAt > previewLifetimeMs) {
        throw new Error("This diff preview expired. Preview the changes again.");
    }
    const branches = await getRepositoryBranches(preview.repository, true);
    const base = branches.find((branch) => branch.name === preview.baseBranch);
    if (!base || base.sha !== preview.baseCommitSha) {
        throw new Error("The base branch changed after preview. Review the diff again before committing.");
    }
    if (preview.createsBranch && branches.some((branch) => branch.name === preview.targetBranch)) {
        throw new Error("That branch now exists. Review the target and preview again.");
    }
    const repositoryPath = (suffix) => repositoryApiPath(preview.repository, suffix);
    const baseCommit = await githubRest("GET", repositoryPath(`git/commits/${base.sha}`));
    if (!baseCommit.tree?.sha) throw new Error("GitHub did not return the base tree for this branch.");
    const treeEntries = [];
    for (const change of preview.changes) {
        const blob = await githubRest("POST", repositoryPath("git/blobs"), {
            content: change.content,
            encoding: "utf-8",
        });
        treeEntries.push({
            path: change.path,
            mode: change.fileMode,
            type: "blob",
            sha: blob.sha,
        });
    }
    const tree = await githubRest("POST", repositoryPath("git/trees"), {
        base_tree: baseCommit.tree.sha,
        tree: treeEntries,
    });
    const commit = await githubRest("POST", repositoryPath("git/commits"), {
        message: preview.commitMessage,
        tree: tree.sha,
        parents: [base.sha],
    });
    if (preview.createsBranch) {
        await githubRest("POST", repositoryPath("git/refs"), {
            ref: `refs/heads/${preview.targetBranch}`,
            sha: commit.sha,
        });
    } else {
        const encodedBranch = preview.targetBranch.split("/").map(encodeURIComponent).join("/");
        await githubRest("PATCH", repositoryPath(`git/refs/heads/${encodedBranch}`), {
            sha: commit.sha,
            force: false,
        });
    }
    branchCache.delete(preview.repository);
    return {
        repository: preview.repository,
        branch: preview.targetBranch,
        commitSha: commit.sha,
        commitUrl: commit.html_url,
        paths: preview.changes.map((change) => change.path),
    };
}

async function preparePullRequest(input) {
    const repository = input?.repository;
    const cache = await readRepositoryCache();
    if (!cache.selected.includes(repository)) throw new Error("Select this repository before creating a pull request.");
    const title = typeof input.title === "string" ? input.title.trim() : "";
    const body = typeof input.body === "string" ? input.body : "";
    if (!title || title.length > 256) throw new Error("Pull request title must contain 1 to 256 characters.");
    if (body.length > 10000) throw new Error("Pull request description must be 10,000 characters or fewer.");
    const branches = await getRepositoryBranches(repository, true);
    if (!branches.some((branch) => branch.name === input.head) ||
        !branches.some((branch) => branch.name === input.base)) {
        throw new Error("Choose existing source and base branches in this repository.");
    }
    if (input.head === input.base) throw new Error("Source and base branches must be different.");
    const confirmationId = randomUUID();
    const preview = {
        repository,
        title,
        body,
        head: input.head,
        base: input.base,
        createdAt: Date.now(),
    };
    pendingPullRequests.set(confirmationId, preview);
    return { confirmationId, ...preview };
}

async function createPullRequest(confirmationId) {
    const preview = pendingPullRequests.get(confirmationId);
    pendingPullRequests.delete(confirmationId);
    if (!preview || Date.now() - preview.createdAt > previewLifetimeMs) {
        throw new Error("This pull request preview expired. Review it again.");
    }
    const cache = await readRepositoryCache();
    if (!cache.selected.includes(preview.repository)) {
        throw new Error("Select this repository before creating a pull request.");
    }
    const branches = await getRepositoryBranches(preview.repository, true);
    if (!branches.some((branch) => branch.name === preview.head) ||
        !branches.some((branch) => branch.name === preview.base)) {
        throw new Error("A pull request branch is no longer available. Review it again.");
    }
    return githubRest("POST", repositoryApiPath(preview.repository, "pulls"), {
        title: preview.title,
        body: preview.body,
        head: preview.head,
        base: preview.base,
    });
}

async function findSyncedIssue(repository, number) {
    if (typeof number !== "number" || !Number.isSafeInteger(number) || number < 1) {
        throw new Error("Choose a valid GitHub issue or pull request.");
    }
    const cache = await readGitHubCache();
    const item = cache.items.find((entry) =>
        entry.source === "github" && entry.repository === repository && entry.number === number,
    );
    if (!item) throw new Error("Refresh GitHub work items before managing this issue or pull request.");
    return item;
}

async function previewIssueUpdate(input) {
    const item = await findSyncedIssue(input.repository, input.number);
    const operation = input.operation;
    const preview = {
        repository: item.repository,
        number: item.number,
        title: item.title,
        operation,
        createdAt: Date.now(),
    };
    if (operation === "comment") {
        if (typeof input.value !== "string" || !input.value.trim() || input.value.length > 5000) {
            throw new Error("Comment must contain 1 to 5,000 characters.");
        }
        preview.value = input.value.trim();
        preview.summary = `Post a comment on ${item.repository}#${item.number}`;
    } else if (operation === "add_label" || operation === "remove_label") {
        if (typeof input.value !== "string" || !input.value.trim() || input.value.length > 100) {
            throw new Error("Label must contain 1 to 100 characters.");
        }
        preview.value = input.value.trim();
        preview.summary = `${operation === "add_label" ? "Add" : "Remove"} label "${preview.value}" on ${item.repository}#${item.number}`;
    } else if (operation === "set_state" && (input.value === "open" || input.value === "closed")) {
        preview.value = input.value;
        preview.summary = `${input.value === "closed" ? "Close" : "Reopen"} ${item.repository}#${item.number}`;
    } else {
        throw new Error("Choose a supported issue or pull request update.");
    }
    const confirmationId = randomUUID();
    pendingIssueUpdates.set(confirmationId, preview);
    return {
        confirmationId,
        summary: preview.summary,
        title: preview.title,
        details: preview.value,
    };
}

async function applyIssueUpdate(confirmationId) {
    const preview = pendingIssueUpdates.get(confirmationId);
    pendingIssueUpdates.delete(confirmationId);
    if (!preview || Date.now() - preview.createdAt > previewLifetimeMs) {
        throw new Error("This update preview expired. Review it again.");
    }
    await findSyncedIssue(preview.repository, preview.number);
    const issuePath = repositoryApiPath(preview.repository, `issues/${preview.number}`);
    if (preview.operation === "comment") {
        return githubRest("POST", `${issuePath}/comments`, { body: preview.value });
    }
    if (preview.operation === "add_label") {
        return githubRest("POST", `${issuePath}/labels`, { labels: [preview.value] });
    }
    if (preview.operation === "remove_label") {
        return githubRest("DELETE", `${issuePath}/labels/${encodeURIComponent(preview.value)}`);
    }
    return githubRest("PATCH", issuePath, { state: preview.value });
}

async function previewIssueCreation(input) {
    const repository = input?.repository;
    const cache = await readRepositoryCache();
    if (!cache.selected.includes(repository)) throw new Error("Select this repository before creating an issue.");
    const title = typeof input.title === "string" ? input.title.trim() : "";
    const body = typeof input.body === "string" ? input.body : "";
    if (!title || title.length > 256) throw new Error("Issue title must contain 1 to 256 characters.");
    if (body.length > 10000) throw new Error("Issue description must be 10,000 characters or fewer.");
    const assignees = Array.isArray(input.assignees) ? [...new Set(input.assignees)] : [];
    if (assignees.length > 10 || assignees.some((login) => typeof login !== "string" || !/^[A-Za-z0-9-]{1,39}$/.test(login))) {
        throw new Error("Choose up to 10 valid GitHub assignees.");
    }
    const milestone = input.milestone === "" || input.milestone === null || typeof input.milestone === "undefined"
        ? null
        : Number(input.milestone);
    if (milestone !== null && (!Number.isSafeInteger(milestone) || milestone < 1)) {
        throw new Error("Choose a valid open milestone.");
    }
    const options = await getIssueCreationOptions(repository);
    const allowedAssignees = new Set(options.assignees.map((entry) => entry.login));
    if (assignees.some((login) => !allowedAssignees.has(login))) {
        throw new Error("An assignee is no longer available. Reload issue options and try again.");
    }
    if (milestone !== null && !options.milestones.some((entry) => entry.number === milestone)) {
        throw new Error("That milestone is no longer open. Reload issue options and try again.");
    }
    const preview = { repository, title, body, assignees, milestone, createdAt: Date.now() };
    const confirmationId = randomUUID();
    pendingIssueCreates.set(confirmationId, preview);
    return { confirmationId, ...preview };
}

async function createIssue(confirmationId) {
    const preview = pendingIssueCreates.get(confirmationId);
    pendingIssueCreates.delete(confirmationId);
    if (!preview || Date.now() - preview.createdAt > previewLifetimeMs) {
        throw new Error("This issue preview expired. Review it again.");
    }
    const cache = await readRepositoryCache();
    if (!cache.selected.includes(preview.repository)) {
        throw new Error("Select this repository before creating an issue.");
    }
    const options = await getIssueCreationOptions(preview.repository);
    const allowedAssignees = new Set(options.assignees.map((entry) => entry.login));
    if (preview.assignees.some((login) => !allowedAssignees.has(login)) ||
        (preview.milestone !== null && !options.milestones.some((entry) => entry.number === preview.milestone))) {
        throw new Error("Issue options changed after review. Preview the issue again.");
    }
    const issue = await githubRest("POST", repositoryApiPath(preview.repository, "issues"), {
        title: preview.title,
        body: preview.body,
        assignees: preview.assignees,
        ...(preview.milestone === null ? {} : { milestone: preview.milestone }),
    });
    return { number: issue.number, title: issue.title, url: issue.html_url };
}

function validateItemInput(input) {
    if (!input || typeof input !== "object" || Array.isArray(input)) {
        throw new Error("Provide an item object.");
    }
    if (typeof input.title !== "string" || !input.title.trim() || input.title.length > 200) {
        throw new Error("Title must contain 1 to 200 characters.");
    }
    const type = input.type ?? "task";
    if (!validTypes.has(type)) throw new Error("Choose task, note, issue, or pull_request.");
    const priority = input.priority ?? "medium";
    if (!validPriorities.has(priority)) throw new Error("Choose low, medium, or high priority.");
    if (typeof input.url !== "undefined" && typeof input.url !== "string") {
        throw new Error("Link must be text.");
    }
    const url = input.url?.trim() ?? "";
    if (url) {
        let parsed;
        try {
            parsed = new URL(url);
        } catch {
            throw new Error("Link must be a valid HTTPS URL.");
        }
        if (parsed.protocol !== "https:") throw new Error("Link must use HTTPS.");
    }
    if (typeof input.notes !== "undefined" && typeof input.notes !== "string") {
        throw new Error("Notes must be text.");
    }
    const notes = input.notes?.trim() ?? "";
    if (notes.length > 2000) throw new Error("Notes must be 2000 characters or fewer.");
    return {
        title: input.title.trim(),
        type,
        priority,
        url,
        notes,
    };
}

async function withDataLock(operation) {
    await ensureDataDirectory();
    let lock;
    for (let attempt = 0; attempt < 40; attempt += 1) {
        try {
            lock = await open(lockPath, "wx");
            break;
        } catch (error) {
            if (error.code !== "EEXIST") throw error;
            await new Promise((resolve) => setTimeout(resolve, 50));
        }
    }
    if (!lock) throw new Error("Dashboard is busy; please retry in a moment.");

    try {
        return await operation();
    } finally {
        await lock.close();
        await rm(lockPath, { force: true });
    }
}

async function saveItems(items) {
    const temporaryPath = `${dataPath}.${process.pid}.tmp`;
    await writeFile(temporaryPath, `${JSON.stringify(items, null, 2)}\n`, "utf8");
    await rename(temporaryPath, dataPath);
}

async function addItem(input) {
    const validated = validateItemInput(input);
    return withDataLock(async () => {
        const items = await readItems();
        const item = {
            id: randomUUID(),
            ...validated,
            status: "open",
            createdAt: new Date().toISOString(),
        };
        items.unshift(item);
        await saveItems(items);
        return item;
    });
}

async function updateStatus(id, status) {
    if (!validStatuses.has(status)) throw new Error("Choose open, in_progress, or done.");
    return withDataLock(async () => {
        const items = await readItems();
        const item = items.find((entry) => entry.id === id);
        if (!item) throw new Error("Dashboard item not found.");
        item.status = status;
        await saveItems(items);
        return item;
    });
}

async function removeItem(id) {
    return withDataLock(async () => {
        const items = await readItems();
        const remaining = items.filter((item) => item.id !== id);
        if (remaining.length === items.length) throw new Error("Dashboard item not found.");
        await saveItems(remaining);
        return { removed: id };
    });
}

const page = `<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <meta name="theme-color" content="#f6f8fa">
  <meta name="copilot-csrf" content="__CSRF_TOKEN__">
  <title>NitePilot</title>
  <style>/* Aileron (Sora Sagano, CC0 1.0) is loaded from the @fontsource/aileron package on jsDelivr, not kept in this repo (public repos hold only our work) */@font-face{font-family:Aileron;font-weight:400;font-display:swap;src:url(https://cdn.jsdelivr.net/npm/@fontsource/aileron@5.3.1/files/aileron-latin-400-normal.woff2) format("woff2")}@font-face{font-family:Aileron;font-weight:700;font-display:swap;src:url(https://cdn.jsdelivr.net/npm/@fontsource/aileron@5.3.1/files/aileron-latin-700-normal.woff2) format("woff2")}
    :root { color-scheme: light dark; --status-bar-color: var(--background-color-default, #f6f8fa); }
    * { box-sizing: border-box; }
    body { margin: 0; background: var(--background-color-default, #f6f8fa); color: var(--text-color-default, #1f2328); font-family: Aileron,var(--font-sans,sans-serif); font-size: var(--text-body-medium, 14px); line-height: var(--leading-body-medium, 20px); }
    main { max-width: 1120px; margin: 0 auto; padding: 24px 24px 40px; }
    header { display: flex; justify-content: space-between; align-items: center; gap: 16px; margin-bottom: 18px; }
    h1 { margin: 0 0 4px; font-size: 26px; line-height: 1.25; }
    .subtitle, .muted { color: var(--text-color-muted, #656d76); }
    .subtitle { margin: 0; }
    .header-actions { display: grid; justify-items: end; gap: 8px; }
    .github-state { color: var(--text-color-muted, #656d76); font-size: 12px; text-align: right; }
    .stats { display: flex; gap: 8px; flex-wrap: wrap; }
    .stat { border: 1px solid var(--border-color-default, #d1d9e0); border-radius: 999px; padding: 4px 10px; white-space: nowrap; }
    .workspace-tabs { display: flex; gap: 4px; overflow-x: auto; overflow-y: hidden; margin: 0 0 18px; border-bottom: 1px solid var(--border-color-default, #d1d9e0); scrollbar-width: thin; }
    .workspace-tabs button { position: relative; flex: 0 0 auto; border: 0; border-radius: 7px 7px 0 0; background: transparent; color: var(--text-color-muted, #656d76); padding: 10px 14px; white-space: nowrap; }
    .workspace-tabs button:hover { background: var(--background-color-inset, #f6f8fa); border-color: transparent; color: var(--text-color-default, #1f2328); }
    .workspace-tabs button[aria-selected="true"] { color: var(--text-color-default, #1f2328); font-weight: 600; }
    .workspace-tabs button[aria-selected="true"]::after { position: absolute; right: 10px; bottom: -1px; left: 10px; height: 2px; background: var(--color-focus-outline, #0969da); content: ""; }
    .tab-panel { min-width: 0; }
    .layout { display: grid; grid-template-columns: minmax(240px, 310px) minmax(0, 1fr); gap: 18px; align-items: start; }
    section, form { border: 1px solid var(--border-color-default, #d1d9e0); border-radius: 12px; background: var(--background-color-default, #fff); }
    form { padding: 16px; display: grid; gap: 12px; }
    .repo-panel, .tracker-panel { margin-top: 0; padding: 16px; }
    .tracker-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(150px, 1fr)); gap: 10px; margin: 12px 0; }
    .tracker-card { border: 1px solid var(--border-color-default, #d1d9e0); border-radius: 8px; padding: 10px; }
    .tracker-card strong { display: block; font-size: 20px; }
    .tracker-table { width: 100%; border-collapse: collapse; margin: 8px 0 16px; }
    .tracker-table th, .tracker-table td { border-bottom: 1px solid var(--border-color-default, #d1d9e0); padding: 6px; text-align: left; }
    .tracker-custom-list, .insight-list { list-style: none; padding: 0; margin: 8px 0; }
    .tracker-custom-list li, .insight-list li { border-bottom: 1px solid var(--border-color-default, #d1d9e0); padding: 8px 0; }
    .repo-search, .repo-insights, .issue-creator, .pull-details { margin-top: 16px; padding-top: 16px; border-top: 1px solid var(--border-color-default, #d1d9e0); display: grid; gap: 10px; }
    .search-controls { display: grid; grid-template-columns: minmax(0, 1fr) auto auto; gap: 8px; }
    .repo-search[hidden], .pull-details[hidden] { display: none !important; }
    .staged-changes { border: 1px solid var(--border-color-default, #d1d9e0); border-radius: 6px; padding: 8px; }
    .repo-preview { max-height: 480px; overflow: auto; padding: 10px; border: 1px solid var(--border-color-default, #d1d9e0); border-radius: 6px; }
    .repo-preview[hidden] { display: none !important; }
    .repo-preview pre { white-space: pre-wrap; overflow-wrap: anywhere; font-family: var(--font-mono, Consolas, monospace); }
    .repo-heading { display: flex; justify-content: space-between; align-items: flex-start; gap: 12px; margin-bottom: 14px; }
    .repo-heading p { margin: 4px 0 0; }
    .repo-controls { display: grid; grid-template-columns: minmax(200px, 1fr) minmax(200px, 1fr); gap: 14px; align-items: start; }
    .repo-controls > div { display: grid; gap: 10px; }
    .repo-selection { min-height: 126px; }
    select:focus, select:focus-visible, select:active { border-color: var(--color-focus-outline, #0969da); outline: 2px solid var(--color-focus-outline, #0969da); outline-offset: 1px; }
    select option { background: var(--background-color-default, #fff); color: var(--text-color-default, #1f2328); }
    h2 { font-size: 16px; margin: 0; }
    label { display: grid; gap: 5px; font-weight: 600; }
    input, select, textarea, button { font: inherit; color: inherit; }
    input, select, textarea { border: 1px solid var(--border-color-default, #d1d9e0); border-radius: 6px; background: var(--background-color-default, #fff); padding: 8px 10px; width: 100%; }
    textarea { min-height: 76px; resize: vertical; }
    button { border: 1px solid var(--border-color-default, #d1d9e0); border-radius: 6px; background: var(--background-color-default, #fff); padding: 7px 10px; cursor: pointer; transition: border-color 140ms ease, background-color 140ms ease, color 140ms ease; }
    button:hover { border-color: var(--color-focus-outline, #0969da); }
    button:focus-visible, a:focus-visible, input:focus-visible, select:focus-visible, textarea:focus-visible { outline: 2px solid var(--color-focus-outline, #0969da); outline-offset: 2px; }
    button:disabled { cursor: not-allowed; opacity: .6; }
    button.primary { background: #1f883d; border-color: #1f883d; color: #fff; font-weight: 600; }
    .list { overflow: hidden; }
    .list-head { padding: 14px 16px; border-bottom: 1px solid var(--border-color-default, #d1d9e0); display: flex; justify-content: space-between; align-items: center; gap: 12px; }
    .filters { display: flex; gap: 6px; }
    .filters button { padding: 5px 9px; }
    .filters button[aria-pressed="true"] { border-color: var(--color-focus-outline, #0969da); color: var(--color-focus-outline, #0969da); }
    #items { list-style: none; padding: 0; margin: 0; }
    .item { padding: 14px 16px; border-bottom: 1px solid var(--border-color-default, #d1d9e0); display: grid; grid-template-columns: 20px minmax(0, 1fr) auto; gap: 10px; align-items: start; }
    .item:last-child { border-bottom: 0; }
    .item input[type="checkbox"] { width: 16px; height: 16px; margin: 2px 0 0; }
    .item input[type="checkbox"]:disabled { opacity: .7; }
    .item-title { font-weight: 600; overflow-wrap: anywhere; }
    .done .item-title { text-decoration: line-through; color: var(--text-color-muted, #656d76); }
    .item-meta { display: flex; flex-wrap: wrap; gap: 6px; margin-top: 6px; align-items: center; }
    .badge { border-radius: 999px; padding: 2px 8px; background: var(--background-color-inset, #f6f8fa); font-size: 12px; }
    .priority-high { color: var(--true-color-red, #cf222e); }
    .priority-low { color: var(--text-color-muted, #656d76); }
    .badge, .badge.priority-high, .badge.priority-low { color: #000; }
    .item-notes { margin: 8px 0 0; white-space: pre-wrap; overflow-wrap: anywhere; }
    .item a { color: var(--color-focus-outline, #0969da); }
    .repo-browser-info { color: var(--text-color-muted, #656d76); font-size: 12px; min-height: 18px; }
    .breadcrumbs { display: flex; gap: 6px; flex-wrap: wrap; margin: 14px 0 8px; }
    .breadcrumbs button { padding: 3px 7px; }
    .repo-files { list-style: none; padding: 0; margin: 0; border-top: 1px solid var(--border-color-default, #d1d9e0); }
    .repo-file { display: flex; justify-content: space-between; gap: 12px; align-items: center; padding: 8px 4px; border-bottom: 1px solid var(--border-color-default, #d1d9e0); overflow-wrap: anywhere; }
    .repo-file-link { text-align: left; border: 0; padding: 2px 0; color: var(--color-focus-outline, #0969da); background: transparent; }
    .repo-file-size { color: var(--text-color-muted, #656d76); white-space: nowrap; font-size: 12px; }
    .file-workspace, .issue-manager { margin-top: 16px; padding-top: 16px; border-top: 1px solid var(--border-color-default, #d1d9e0); display: grid; gap: 10px; }
    .file-workspace[hidden], .issue-manager[hidden], [hidden] { display: none !important; }
    .file-workspace textarea { min-height: 240px; font-family: var(--font-mono, Consolas, monospace); white-space: pre; }
    .file-workspace input[type="checkbox"], .issue-manager input[type="checkbox"] { width: auto; }
    .workflow-actions, .workflow-review { display: flex; gap: 8px; align-items: center; flex-wrap: wrap; }
    .workflow-review label { display: flex; grid-template-columns: auto 1fr; align-items: center; gap: 7px; }
    .workflow-review p { white-space: pre-wrap; overflow-wrap: anywhere; }
    .diff-view { max-height: 280px; overflow: auto; padding: 10px; border: 1px solid var(--border-color-default, #d1d9e0); border-radius: 6px; background: var(--background-color-default, #fff); font: 12px/1.5 var(--font-mono, Consolas, monospace); }
    .diff-view div { white-space: pre-wrap; overflow-wrap: anywhere; }
    .diff-removed { color: #82071e; background: #ffebe9; }
    .diff-added { color: #116329; background: #dafbe1; }
    .workflow-status { color: var(--text-color-muted, #656d76); min-height: 18px; }
    .delete { color: var(--text-color-muted, #656d76); padding: 4px 7px; }
    .empty { padding: 32px 16px; text-align: center; color: var(--text-color-muted, #656d76); }
    #message { min-height: 20px; color: var(--true-color-red, #cf222e); }
    @media (max-width: 680px) { main { padding: 20px 14px 36px; } header { display: block; } .header-actions { justify-items: start; margin-top: 14px; } .github-state { text-align: left; } .workspace-tabs { margin-right: -14px; margin-left: -14px; padding: 0 14px; } .layout, .repo-controls, .search-controls { grid-template-columns: 1fr; } .repo-heading { align-items: flex-start; flex-direction: column; } }
  </style>
</head>
<body>
  <main>
    <header>
      <div><h1>NitePilot</h1><p class="subtitle">Your personal workspace for tasks, numbers, and GitHub work.</p></div>
      <div class="header-actions">
        <button type="button" id="github-refresh">Refresh GitHub</button>
        <div class="github-state" id="github-state" aria-live="polite">Checking GitHub connection…</div>
        <div class="stats" id="stats" aria-live="polite"></div>
      </div>
    </header>
    <nav class="workspace-tabs" role="tablist" aria-label="Workspace sections">
      <button class="workspace-tab" id="tab-dashboard" type="button" role="tab" aria-controls="panel-dashboard" aria-selected="true" tabindex="0" data-tab="dashboard">Dashboard</button>
      <button class="workspace-tab" id="tab-trackers" type="button" role="tab" aria-controls="panel-trackers" aria-selected="false" tabindex="-1" data-tab="trackers">Trackers</button>
      <button class="workspace-tab" id="tab-repositories" type="button" role="tab" aria-controls="panel-repositories" aria-selected="false" tabindex="-1" data-tab="repositories">Repositories</button>
    </nav>
    <div class="tab-panel" id="panel-dashboard" role="tabpanel" aria-labelledby="tab-dashboard" tabindex="0">
    <div class="layout">
      <form id="new-item">
        <h2>Add to your work</h2>
        <label>Title<input name="title" maxlength="200" required placeholder="What needs your attention?"></label>
        <label>Type<select name="type"><option value="task">Task</option><option value="note">Note</option><option value="issue">GitHub issue</option><option value="pull_request">Pull request</option></select></label>
        <label>Priority<select name="priority"><option value="medium">Medium</option><option value="high">High</option><option value="low">Low</option></select></label>
        <label>Link <span class="muted">(optional HTTPS URL)</span><input name="url" type="url" placeholder="https://github.com/..."></label>
        <label>Notes<textarea name="notes" maxlength="2000" placeholder="Context, next steps, or details"></textarea></label>
        <button class="primary" type="submit">Add item</button>
        <div id="message" role="status" aria-live="polite"></div>
      </form>
      <section class="list" aria-label="Work items">
        <div class="list-head"><h2>Work items</h2><div class="filters" role="group" aria-label="Filter items"><button type="button" data-filter="all" aria-pressed="true">All</button><button type="button" data-filter="open" aria-pressed="false">Open</button><button type="button" data-filter="done" aria-pressed="false">Done</button></div></div>
        <ul id="items"></ul>
      </section>
    </div>
    <section class="issue-manager" id="issue-manager" hidden aria-label="Issue and pull request updates">
      <h2 id="issue-manager-title">Update GitHub work</h2>
      <label>Update type<select id="issue-operation"><option value="comment">Post a comment</option><option value="add_label">Add a label</option><option value="remove_label">Remove a label</option><option value="set_state">Change open/closed state</option></select></label>
      <label id="issue-value-label">Comment<textarea id="issue-value" maxlength="5000"></textarea></label>
      <label id="issue-state-label" hidden>State<select id="issue-state"><option value="closed">Closed</option><option value="open">Open</option></select></label>
      <button type="button" id="preview-issue-update">Review update</button>
      <p class="workflow-status" id="issue-update-status" aria-live="polite"></p>
      <div class="workflow-review" id="issue-update-review" hidden>
        <p id="issue-update-summary"></p>
        <p id="issue-update-details"></p>
        <label><input id="confirm-issue-review" type="checkbox"> I reviewed this update and want to apply it.</label>
        <button type="button" id="confirm-issue-update" disabled>Confirm update</button>
      </div>
    </section>
    <section class="pull-details" id="pull-details" hidden aria-label="Pull request health details">
      <h2 id="pull-details-title">Pull request details</h2>
      <div class="workflow-status" id="pull-details-status" aria-live="polite"></div>
      <div id="pull-details-summary"></div>
      <h3>Reviews</h3>
      <ul class="insight-list" id="pull-details-reviews"></ul>
      <h3>Checks</h3>
      <ul class="insight-list" id="pull-details-checks"></ul>
    </section>
    </div>
    <div class="tab-panel" id="panel-trackers" role="tabpanel" aria-labelledby="tab-trackers" tabindex="0" hidden>
    <section class="tracker-panel" aria-label="Number trackers">
      <div class="repo-heading">
        <div><h2>Number trackers</h2><p class="muted">Dashboard counts, GitHub activity, repository metrics, and your own targets.</p></div>
        <button type="button" id="refresh-trackers">Refresh GitHub numbers</button>
      </div>
      <div class="workflow-status" id="tracker-status" aria-live="polite"></div>
      <h3>Dashboard counts</h3>
      <div class="tracker-grid" id="dashboard-counts"></div>
      <h3>GitHub activity · recent months</h3>
      <p class="muted">Counts come from recent events in selected repositories (up to 90 days); values marked ≥ reached the 300-event-per-repository cap.</p>
      <div id="activity-trackers"></div>
      <h3>Selected repository metrics</h3>
      <div id="repository-metrics"></div>
      <h3>Custom counters and targets</h3>
      <ul class="tracker-custom-list" id="custom-trackers"></ul>
      <form id="custom-tracker-form">
        <label>Tracker name<input name="name" maxlength="80" required placeholder="Example: monthly sales"></label>
        <label>Current value<input name="value" type="number" step="any" required></label>
        <label>Target (optional)<input name="target" type="number" step="any"></label>
        <label>Unit (optional)<input name="unit" maxlength="20" placeholder="tickets, %, hours"></label>
        <button class="primary" type="submit">Add counter</button>
      </form>
    </section>
    </div>
    <div class="tab-panel" id="panel-repositories" role="tabpanel" aria-labelledby="tab-repositories" tabindex="0" hidden>
    <section class="repo-panel" aria-label="GitHub repositories">
      <div class="repo-heading">
        <div><h2>Repositories and files</h2><p class="muted">Search, preview, compare, and edit selected repositories. Commits always require diff review and confirmation.</p></div>
        <button type="button" id="load-repositories">Load repositories</button>
      </div>
      <div class="repo-controls">
        <label>Selected repositories<select class="repo-selection" id="repo-selection" multiple aria-describedby="repo-status"></select></label>
        <div>
          <button type="button" id="save-repositories">Save selection</button>
          <label>Browse repository<select id="repo-browser"></select></label>
          <label>Browse branch<select id="repo-branch" disabled></select></label>
          <label>Commit to<select id="commit-branch" disabled></select></label>
          <div id="new-branch-options" hidden>
            <label>Base branch<select id="new-branch-base"></select></label>
            <label>New branch name<input id="new-branch-name" maxlength="200" placeholder="feature/short-description"></label>
          </div>
          <div class="repo-browser-info" id="repo-status" aria-live="polite"></div>
        </div>
      </div>
      <section class="repo-search" aria-label="Repository search">
        <h3>Search selected repository</h3>
        <div class="search-controls">
          <input id="repo-search-query" maxlength="200" placeholder="Search filenames or file contents">
          <select id="repo-search-mode" aria-label="Search type"><option value="content">Content</option><option value="filename">Filename</option></select>
          <button type="button" id="run-repo-search">Search</button>
        </div>
        <div class="workflow-status" id="repo-search-status" aria-live="polite"></div>
        <ul class="insight-list" id="repo-search-results"></ul>
      </section>
      <nav class="breadcrumbs" id="repo-breadcrumbs" aria-label="Repository path"></nav>
      <ul class="repo-files" id="repo-files" aria-live="polite"></ul>
      <div class="workflow-actions">
        <button type="button" id="new-file-button" disabled>Create a file</button>
      </div>
      <section class="file-workspace" id="file-workspace" hidden aria-label="File editor">
        <h3 id="file-title"></h3>
        <textarea id="file-content" readonly spellcheck="false" aria-label="File content"></textarea>
        <div class="workflow-actions">
          <button type="button" id="enable-editing" disabled>Edit file</button>
          <label>Commit message<input id="commit-message" maxlength="200" placeholder="Describe this change" disabled></label>
          <button type="button" id="stage-file-change" disabled>Stage file</button>
        </div>
        <div class="repo-preview" id="repo-file-preview" hidden></div>
        <div class="workflow-status" id="file-workflow-status" aria-live="polite"></div>
      </section>
      <section class="file-workspace" id="staged-workspace" aria-label="Staged file changes">
        <h3>Staged changes</h3>
        <ul class="insight-list" id="staged-file-list"></ul>
        <button type="button" id="preview-file-change" disabled>Review staged commit</button>
        <div class="diff-view" id="file-diff" hidden></div>
        <div class="workflow-review" id="file-review" hidden>
          <label><input id="confirm-file-review" type="checkbox"> I reviewed this diff and want to commit it.</label>
          <button type="button" id="confirm-file-commit" disabled>Confirm and commit</button>
        </div>
      </section>
      <section class="repo-insights" aria-label="Commit history and branch comparison">
        <h3>Commit history</h3>
        <div class="workflow-actions">
          <select id="history-branch" aria-label="History branch"></select>
          <button type="button" id="load-commit-history" disabled>Load history</button>
        </div>
        <ul class="insight-list" id="commit-history"></ul>
        <h3>Compare branches</h3>
        <div class="workflow-actions">
          <label>Base<select id="compare-base"></select></label>
          <label>Compare with<select id="compare-head"></select></label>
          <button type="button" id="compare-branches" disabled>Compare</button>
        </div>
        <div class="workflow-status" id="compare-status" aria-live="polite"></div>
        <div id="compare-results"></div>
      </section>
      <section class="issue-creator" aria-label="Create GitHub issue">
        <h3>Create an issue</h3>
        <label>Title<input id="new-issue-title" maxlength="256"></label>
        <label>Description<textarea id="new-issue-body" maxlength="10000"></textarea></label>
        <label>Assignees<select id="new-issue-assignees" multiple></select></label>
        <label>Milestone<select id="new-issue-milestone"><option value="">No milestone</option></select></label>
        <button type="button" id="load-issue-options" disabled>Load assignees and milestones</button>
        <button type="button" id="preview-issue-create" disabled>Review issue</button>
        <div class="workflow-status" id="issue-create-status" aria-live="polite"></div>
        <div class="workflow-review" id="issue-create-review" hidden>
          <p id="issue-create-summary"></p>
          <label><input id="confirm-issue-create-review" type="checkbox"> I reviewed these issue details.</label>
          <button type="button" id="confirm-issue-create" disabled>Create issue</button>
        </div>
      </section>
      <details class="file-workspace" id="pull-request-workflow">
        <summary>Create a pull request</summary>
        <label>Title<input id="pull-title" maxlength="256"></label>
        <label>Description<textarea id="pull-body" maxlength="10000"></textarea></label>
        <label>Source branch<select id="pull-head"></select></label>
        <label>Base branch<select id="pull-base"></select></label>
        <button type="button" id="preview-pull-request" disabled>Review pull request</button>
        <div class="workflow-status" id="pull-request-status" aria-live="polite"></div>
        <div class="workflow-review" id="pull-request-review" hidden>
          <p id="pull-request-summary"></p>
          <label><input id="confirm-pull-review" type="checkbox"> I reviewed these pull request details.</label>
          <button type="button" id="confirm-pull-create" disabled>Create pull request</button>
        </div>
      </details>
    </section>
    </div>
  </main>
  <script>
    const list = document.querySelector("#items");
    const stats = document.querySelector("#stats");
    const trackerStatus = document.querySelector("#tracker-status");
    const refreshTrackersButton = document.querySelector("#refresh-trackers");
    const dashboardCounts = document.querySelector("#dashboard-counts");
    const activityTrackers = document.querySelector("#activity-trackers");
    const repositoryMetrics = document.querySelector("#repository-metrics");
    const customTrackers = document.querySelector("#custom-trackers");
    const customTrackerForm = document.querySelector("#custom-tracker-form");
    const repoSearchQuery = document.querySelector("#repo-search-query");
    const repoSearchMode = document.querySelector("#repo-search-mode");
    const runRepoSearchButton = document.querySelector("#run-repo-search");
    const repoSearchStatus = document.querySelector("#repo-search-status");
    const repoSearchResults = document.querySelector("#repo-search-results");
    const githubState = document.querySelector("#github-state");
    const githubRefresh = document.querySelector("#github-refresh");
    const repositoryPicker = document.querySelector("#repo-selection");
    const repositoryBrowser = document.querySelector("#repo-browser");
    const browseBranch = document.querySelector("#repo-branch");
    const commitBranch = document.querySelector("#commit-branch");
    const newBranchOptions = document.querySelector("#new-branch-options");
    const newBranchBase = document.querySelector("#new-branch-base");
    const newBranchName = document.querySelector("#new-branch-name");
    const repositoryStatus = document.querySelector("#repo-status");
    const repositoryFiles = document.querySelector("#repo-files");
    const breadcrumbs = document.querySelector("#repo-breadcrumbs");
    const loadRepositoriesButton = document.querySelector("#load-repositories");
    const saveRepositoriesButton = document.querySelector("#save-repositories");
    const newFileButton = document.querySelector("#new-file-button");
    const fileWorkspace = document.querySelector("#file-workspace");
    const repoFilePreview = document.querySelector("#repo-file-preview");
    const fileTitle = document.querySelector("#file-title");
    const fileContent = document.querySelector("#file-content");
    const enableEditing = document.querySelector("#enable-editing");
    const commitMessage = document.querySelector("#commit-message");
    const previewFileChange = document.querySelector("#preview-file-change");
    const stageFileChange = document.querySelector("#stage-file-change");
    const fileDiff = document.querySelector("#file-diff");
    const fileReview = document.querySelector("#file-review");
    const confirmFileReview = document.querySelector("#confirm-file-review");
    const confirmFileCommit = document.querySelector("#confirm-file-commit");
    const fileWorkflowStatus = document.querySelector("#file-workflow-status");
    const stagedFileList = document.querySelector("#staged-file-list");
    const historyBranch = document.querySelector("#history-branch");
    const loadCommitHistoryButton = document.querySelector("#load-commit-history");
    const commitHistory = document.querySelector("#commit-history");
    const compareBase = document.querySelector("#compare-base");
    const compareHead = document.querySelector("#compare-head");
    const compareBranchesButton = document.querySelector("#compare-branches");
    const compareStatus = document.querySelector("#compare-status");
    const compareResults = document.querySelector("#compare-results");
    const loadIssueOptionsButton = document.querySelector("#load-issue-options");
    const newIssueTitle = document.querySelector("#new-issue-title");
    const newIssueBody = document.querySelector("#new-issue-body");
    const newIssueAssignees = document.querySelector("#new-issue-assignees");
    const newIssueMilestone = document.querySelector("#new-issue-milestone");
    const previewIssueCreateButton = document.querySelector("#preview-issue-create");
    const issueCreateStatus = document.querySelector("#issue-create-status");
    const issueCreateReview = document.querySelector("#issue-create-review");
    const issueCreateSummary = document.querySelector("#issue-create-summary");
    const confirmIssueCreateReview = document.querySelector("#confirm-issue-create-review");
    const confirmIssueCreateButton = document.querySelector("#confirm-issue-create");
    const pullDetails = document.querySelector("#pull-details");
    const pullDetailsTitle = document.querySelector("#pull-details-title");
    const pullDetailsStatus = document.querySelector("#pull-details-status");
    const pullDetailsSummary = document.querySelector("#pull-details-summary");
    const pullDetailsReviews = document.querySelector("#pull-details-reviews");
    const pullDetailsChecks = document.querySelector("#pull-details-checks");
    const pullHead = document.querySelector("#pull-head");
    const pullBase = document.querySelector("#pull-base");
    const pullTitle = document.querySelector("#pull-title");
    const pullBody = document.querySelector("#pull-body");
    const previewPullRequestButton = document.querySelector("#preview-pull-request");
    const pullRequestStatus = document.querySelector("#pull-request-status");
    const pullRequestReview = document.querySelector("#pull-request-review");
    const pullRequestSummary = document.querySelector("#pull-request-summary");
    const confirmPullReview = document.querySelector("#confirm-pull-review");
    const confirmPullCreate = document.querySelector("#confirm-pull-create");
    const issueManager = document.querySelector("#issue-manager");
    const issueManagerTitle = document.querySelector("#issue-manager-title");
    const issueOperation = document.querySelector("#issue-operation");
    const issueValueLabel = document.querySelector("#issue-value-label");
    const issueValue = document.querySelector("#issue-value");
    const issueStateLabel = document.querySelector("#issue-state-label");
    const issueState = document.querySelector("#issue-state");
    const previewIssueUpdateButton = document.querySelector("#preview-issue-update");
    const issueUpdateStatus = document.querySelector("#issue-update-status");
    const issueUpdateReview = document.querySelector("#issue-update-review");
    const issueUpdateSummary = document.querySelector("#issue-update-summary");
    const issueUpdateDetails = document.querySelector("#issue-update-details");
    const confirmIssueReview = document.querySelector("#confirm-issue-review");
    const confirmIssueUpdate = document.querySelector("#confirm-issue-update");
    const message = document.querySelector("#message");
    const csrfToken = document.querySelector('meta[name="copilot-csrf"]').content;
    const workspaceTabs = Array.from(document.querySelectorAll(".workspace-tab"));
    function selectWorkspaceTab(tab, options = {}) {
      for (const candidate of workspaceTabs) {
        const selected = candidate === tab;
        candidate.setAttribute("aria-selected", String(selected));
        candidate.tabIndex = selected ? 0 : -1;
        document.getElementById(candidate.getAttribute("aria-controls")).hidden = !selected;
      }
      if (options.focus) tab.focus();
      if (options.updateHash !== false && location.hash !== "#" + tab.dataset.tab) {
        history.replaceState(null, "", "#" + tab.dataset.tab);
      }
    }
    for (const tab of workspaceTabs) {
      tab.addEventListener("click", () => selectWorkspaceTab(tab));
      tab.addEventListener("keydown", (event) => {
        const index = workspaceTabs.indexOf(tab);
        let nextIndex = index;
        if (event.key === "ArrowRight") nextIndex = (index + 1) % workspaceTabs.length;
        else if (event.key === "ArrowLeft") nextIndex = (index + workspaceTabs.length - 1) % workspaceTabs.length;
        else if (event.key === "Home") nextIndex = 0;
        else if (event.key === "End") nextIndex = workspaceTabs.length - 1;
        else return;
        event.preventDefault();
        selectWorkspaceTab(workspaceTabs[nextIndex], { focus: true });
      });
    }
    const requestedTab = location.hash.slice(1);
    selectWorkspaceTab(workspaceTabs.find((tab) => tab.dataset.tab === requestedTab) || workspaceTabs[0], { updateHash: false });
    let filter = "all";
    let items = [];
    let activeFile = null;
    let selectedGitHubItem = null;
    let filePreviewId = "";
    let pullPreviewId = "";
    let issuePreviewId = "";
    let repositoryBranches = [];
    let stagedFiles = [];
    let issueCreatePreviewId = "";
    let cachedTrackerData = null;
    const labels = { task: "Task", note: "Note", issue: "Issue", pull_request: "Pull request" };
    async function request(path, options) {
      const method = options?.method || "GET";
      const headers = { "Content-Type": "application/json", ...(options?.headers || {}) };
      if (method !== "GET") headers["X-Copilot-CSRF"] = csrfToken;
      const response = await fetch(path, { ...options, method, headers });
      const payload = await response.json();
      if (!response.ok) {
        if (response.status === 401) githubState.textContent = "Sign in with GitHub to use NitePilot.";
        throw new Error(payload.error || "Could not update your dashboard.");
      }
      return payload;
    }
    function render() {
      const openCount = items.filter((item) => item.status !== "done").length;
      stats.replaceChildren();
      for (const text of [items.length + " total", openCount + " open"]) {
        const pill = document.createElement("span");
        pill.className = "stat";
        pill.textContent = text;
        stats.append(pill);
      }
      list.replaceChildren();
      const visible = items.filter((item) => filter === "all" || (filter === "done" ? item.status === "done" : item.status !== "done"));
      if (!visible.length) {
        const empty = document.createElement("li");
        empty.className = "empty";
        empty.textContent = items.length ? "Nothing in this view." : "Your dashboard is clear. Add a task, note, issue, or pull request to get started.";
        list.append(empty);
        return;
      }
      for (const item of visible) {
        const row = document.createElement("li");
        row.className = "item" + (item.status === "done" ? " done" : "");
        const check = document.createElement("input");
        check.type = "checkbox";
        check.checked = item.status === "done";
        check.disabled = item.source === "github";
        check.setAttribute("aria-label", "Mark " + item.title + (check.checked ? " open" : " done"));
        check.addEventListener("change", async () => {
          try { await request("/api/items/" + encodeURIComponent(item.id), { method: "PATCH", body: JSON.stringify({ status: check.checked ? "done" : "open" }) }); await refresh(); }
          catch (error) { check.checked = !check.checked; message.textContent = error.message; }
        });
        const content = document.createElement("div");
        const title = document.createElement("div");
        title.className = "item-title";
        title.textContent = item.title;
        content.append(title);
        const meta = document.createElement("div");
        meta.className = "item-meta";
        const type = document.createElement("span");
        type.className = "badge";
        type.textContent = labels[item.type] || item.type;
        const priority = document.createElement("span");
        priority.className = "badge priority-" + item.priority;
        priority.textContent = item.priority + " priority";
        meta.append(type, priority);
        if (item.source === "github") {
          const source = document.createElement("span");
          source.className = "badge";
          source.textContent = "GitHub";
          meta.append(source);
        }
        if (item.type === "pull_request" && item.pullRequest) {
          for (const value of [
            "Reviews: " + item.pullRequest.reviewDecision,
            "Checks: " + item.pullRequest.checks,
            item.pullRequest.additions + " additions / " + item.pullRequest.deletions + " deletions",
          ]) {
            const badge = document.createElement("span");
            badge.className = "badge";
            badge.textContent = value;
            meta.append(badge);
          }
        }
        if (item.url) {
          const link = document.createElement("a");
          link.href = item.url;
          link.target = "_blank";
          link.rel = "noopener noreferrer";
          link.textContent = "Open link";
          meta.append(link);
        }
        content.append(meta);
        if (item.notes) {
          const note = document.createElement("p");
          note.className = "item-notes";
          note.textContent = item.notes;
          content.append(note);
        }
        row.append(check, content);
        if (item.source === "github") {
          if (item.type === "pull_request") {
            const details = document.createElement("button");
            details.className = "delete";
            details.type = "button";
            details.textContent = "PR health";
            details.setAttribute("aria-label", "View pull request health for " + item.title);
            details.addEventListener("click", () => loadPullRequestDetails(item));
            row.append(details);
          }
          const manage = document.createElement("button");
          manage.className = "delete";
          manage.type = "button";
          manage.textContent = "Manage";
          manage.setAttribute("aria-label", "Manage " + item.title);
          manage.addEventListener("click", () => {
            selectedGitHubItem = item;
            issueManager.hidden = false;
            issueManagerTitle.textContent = "Update " + item.repository + "#" + item.number;
            issueUpdateStatus.textContent = "";
            issueUpdateReview.hidden = true;
            issuePreviewId = "";
            confirmIssueReview.checked = false;
            confirmIssueUpdate.disabled = true;
            issueManager.scrollIntoView({ behavior: "smooth", block: "nearest" });
          });
          row.append(manage);
        } else {
          const remove = document.createElement("button");
          remove.className = "delete";
          remove.type = "button";
          remove.textContent = "Remove";
          remove.setAttribute("aria-label", "Remove " + item.title);
          remove.addEventListener("click", async () => {
            try { await request("/api/items/" + encodeURIComponent(item.id), { method: "DELETE" }); await refresh(); }
            catch (error) { message.textContent = error.message; }
          });
          row.append(remove);
        }
        list.append(row);
      }
    }
    function renderRepositories(cache) {
      const selected = new Set(cache.selected);
      repositoryPicker.replaceChildren();
      for (const repository of cache.repositories) {
        const option = document.createElement("option");
        option.value = repository.name;
        option.textContent = repository.name + (repository.isPrivate ? " · Private" : "");
        option.selected = selected.has(repository.name);
        repositoryPicker.append(option);
      }
      repositoryBrowser.replaceChildren();
      const visibleRepositories = cache.repositories.filter((repository) => selected.has(repository.name));
      for (const repository of visibleRepositories) {
        const option = document.createElement("option");
        option.value = repository.name;
        option.textContent = repository.name;
        repositoryBrowser.append(option);
      }
      repositoryBrowser.disabled = visibleRepositories.length === 0;
      if (visibleRepositories.length) {
        const previousRepository = repositoryBrowser.value;
        const current = visibleRepositories.some((repository) => repository.name === repositoryBrowser.value)
          ? repositoryBrowser.value
          : visibleRepositories[0].name;
        repositoryBrowser.value = current;
        if (previousRepository && previousRepository !== current) {
          activeFile = null;
          fileWorkspace.hidden = true;
          invalidateIssueCreatePreview();
          repoSearchResults.replaceChildren();
        }
        loadRepositoryBranches(current).then(() => loadRepositoryFiles(current, ""));
      } else {
        repositoryStatus.textContent = cache.repositories.length
          ? "Select one or more repositories, then save your selection."
          : "Load repositories to begin.";
        repositoryFiles.replaceChildren();
        breadcrumbs.replaceChildren();
        browseBranch.replaceChildren();
        commitBranch.replaceChildren();
        browseBranch.disabled = true;
        commitBranch.disabled = true;
        newFileButton.disabled = true;
      }
      loadRepositoriesButton.textContent = cache.repositories.length ? "Refresh repositories" : "Load repositories";
    }
    function renderRepositoryFiles(result) {
      repositoryFiles.replaceChildren();
      breadcrumbs.replaceChildren();
      const pathParts = result.path ? result.path.split("/") : [];
      const root = document.createElement("button");
      root.type = "button";
      root.textContent = result.repository;
      root.addEventListener("click", () => loadRepositoryFiles(result.repository, "", result.branch));
      breadcrumbs.append(root);
      for (let index = 0; index < pathParts.length; index += 1) {
        const path = pathParts.slice(0, index + 1).join("/");
        const crumb = document.createElement("button");
        crumb.type = "button";
        crumb.textContent = pathParts[index];
        crumb.addEventListener("click", () => loadRepositoryFiles(result.repository, path, result.branch));
        breadcrumbs.append(crumb);
      }
      const entries = [...result.entries].sort((a, b) => {
        if (a.type === "tree" && b.type !== "tree") return -1;
        if (b.type === "tree" && a.type !== "tree") return 1;
        return a.name.localeCompare(b.name);
      });
      if (!entries.length) {
        const empty = document.createElement("li");
        empty.className = "repo-file";
        empty.textContent = "This folder is empty.";
        repositoryFiles.append(empty);
      }
      for (const entry of entries) {
        const row = document.createElement("li");
        row.className = "repo-file";
        if (entry.type === "tree") {
          const folder = document.createElement("button");
          folder.className = "repo-file-link";
          folder.type = "button";
          folder.textContent = "📁 " + entry.name;
          folder.addEventListener("click", () => loadRepositoryFiles(result.repository, entry.path, result.branch));
          row.append(folder);
        } else {
          const file = document.createElement("button");
          file.className = "repo-file-link";
          file.type = "button";
          file.textContent = "📄 " + entry.name;
          file.addEventListener("click", () => openRepositoryFile(result.repository, entry.path, result.branch));
          row.append(file);
        }
        if (entry.size !== null) {
          const size = document.createElement("span");
          size.className = "repo-file-size";
          size.textContent = entry.size.toLocaleString() + " bytes";
          row.append(size);
        }
        repositoryFiles.append(row);
      }
      repositoryStatus.textContent = result.repository + " · " + result.branch + " · " + (result.path || "root");
    }
    async function loadRepositoryBranches(repository) {
      if (!repository) return;
      repositoryStatus.textContent = "Loading branches…";
      try {
        const query = new URLSearchParams({ repository });
        const branches = await request("/api/github/branches?" + query);
        if (repositoryBrowser.value !== repository) return;
        repositoryBranches = branches;
        const previousBrowse = browseBranch.value;
        const previousCommit = commitBranch.value;
        const previousHead = pullHead.value;
        const previousBase = pullBase.value;
        const previousHistory = historyBranch.value;
        const previousCompareBase = compareBase.value;
        const previousCompareHead = compareHead.value;
        const fill = (select, selected, includeNewBranch) => {
          select.replaceChildren();
          for (const branch of branches) {
            const option = document.createElement("option");
            option.value = branch.name;
            option.textContent = branch.name + (branch.protected ? " · protected" : "");
            option.selected = branch.name === selected;
            select.append(option);
          }
          if (includeNewBranch) {
            const option = document.createElement("option");
            option.value = "__new_branch__";
            option.textContent = "Create a new branch…";
            option.selected = selected === "__new_branch__";
            select.append(option);
          }
        };
        const repo = (await request("/api/github/repositories")).repositories.find((entry) => entry.name === repository);
        const defaultBranch = repo?.defaultBranch || branches[0]?.name || "";
        const preferred = (value) => branches.some((branch) => branch.name === value) ? value : defaultBranch;
        fill(browseBranch, preferred(previousBrowse), false);
        fill(commitBranch, preferred(previousCommit), true);
        fill(newBranchBase, defaultBranch, false);
        fill(pullHead, preferred(previousHead), false);
        fill(pullBase, preferred(previousBase), false);
        fill(historyBranch, preferred(previousHistory), false);
        fill(compareBase, preferred(previousCompareBase), false);
        fill(compareHead, preferred(previousCompareHead) === defaultBranch
          ? (branches.find((branch) => branch.name !== defaultBranch)?.name || defaultBranch)
          : preferred(previousCompareHead), false);
        browseBranch.disabled = branches.length === 0;
        commitBranch.disabled = branches.length === 0;
        historyBranch.disabled = branches.length === 0;
        loadCommitHistoryButton.disabled = branches.length === 0;
        compareBase.disabled = branches.length < 2;
        compareHead.disabled = branches.length < 2;
        compareBranchesButton.disabled = branches.length < 2;
        loadIssueOptionsButton.disabled = false;
        previewIssueCreateButton.disabled = false;
        previewPullRequestButton.disabled = branches.length < 2;
        newFileButton.disabled = branches.length === 0;
        repositoryStatus.textContent = repository + " · " + branches.length + " branches";
        updateNewBranchOptions();
      } catch (error) {
        repositoryStatus.textContent = error.message;
      }
    }
    function updateNewBranchOptions() {
      const creating = commitBranch.value === "__new_branch__";
      newBranchOptions.hidden = !creating;
      newBranchName.required = creating;
    }
    async function loadRepositoryFiles(repository, path, branch) {
      if (!repository) return;
      repositoryStatus.textContent = "Loading files…";
      try {
        const query = new URLSearchParams({ repository, path, branch: branch || browseBranch.value });
        const result = await request("/api/github/tree?" + query);
        renderRepositoryFiles(result);
      } catch (error) {
        repositoryStatus.textContent = error.message;
      }
    }
    async function openRepositoryFile(repository, path, branch) {
      fileWorkflowStatus.textContent = "Loading file…";
      fileWorkspace.hidden = false;
      fileReview.hidden = true;
      fileDiff.hidden = true;
      try {
        const query = new URLSearchParams({ repository, path, branch });
        const file = await request("/api/github/preview?" + query);
        if (!file) throw new Error("File not found on this branch.");
        repoFilePreview.replaceChildren();
        repoFilePreview.hidden = false;
        fileTitle.textContent = repository + " · " + path + " · " + branch;
        if (file.kind === "image") {
          activeFile = null;
          fileContent.hidden = true;
          const image = document.createElement("img");
          image.src = file.dataUrl;
          image.alt = repository + "/" + path;
          image.style.maxWidth = "100%";
          image.style.maxHeight = "480px";
          repoFilePreview.append(image);
          enableEditing.disabled = true;
          stageFileChange.disabled = true;
          fileWorkflowStatus.textContent = "Image preview is read-only.";
          return;
        }
        activeFile = { ...file, mode: "edit" };
        fileContent.hidden = false;
        fileContent.value = file.content;
        fileContent.readOnly = true;
        if (/\.(md|txt)$/i.test(path)) {
          fileContent.readOnly = false;
          enableEditing.disabled = true;
          enableEditing.textContent = "Quick edit enabled";
          commitMessage.disabled = false;
          stageFileChange.disabled = false;
          stageFileChange.textContent = "Quick stage .txt/.md";
          fileWorkflowStatus.textContent = "Quick edit is available for this .txt/.md file. Stage it, then review and confirm the commit.";
        } else {
          enableEditing.disabled = false;
          enableEditing.textContent = "Edit file";
          commitMessage.disabled = stagedFiles.length === 0;
          stageFileChange.disabled = true;
          stageFileChange.textContent = "Stage file";
          fileWorkflowStatus.textContent = "Read-only until you choose Edit file.";
        }
        if (!stagedFiles.length) commitMessage.value = "";
        renderFilePreview(file);
        renderStagedFiles();
      } catch (error) {
        activeFile = null;
        fileWorkflowStatus.textContent = error.message;
      }
    }
    function renderFilePreview(file) {
      repoFilePreview.replaceChildren();
      repoFilePreview.hidden = false;
      if (/\.md$/i.test(file.path)) {
        renderMarkdownPreview(repoFilePreview, file.content);
      } else {
        const pre = document.createElement("pre");
        pre.textContent = /\.json$/i.test(file.path) ? formatJson(file.content) : file.content;
        repoFilePreview.append(pre);
      }
    }
    function formatJson(content) {
      try {
        return JSON.stringify(JSON.parse(content), null, 2);
      } catch {
        return content;
      }
    }
    function renderMarkdownPreview(container, markdown) {
      container.replaceChildren();
      let codeLines = null;
      let list = null;
      const flushList = () => {
        if (list) container.append(list);
        list = null;
      };
      for (const line of markdown.split(/\r?\n/)) {
        if (line.startsWith(String.fromCharCode(96).repeat(3))) {
          flushList();
          if (codeLines) {
            const pre = document.createElement("pre");
            pre.textContent = codeLines.join("\n");
            container.append(pre);
            codeLines = null;
          } else {
            codeLines = [];
          }
          continue;
        }
        if (codeLines) {
          codeLines.push(line);
          continue;
        }
        const heading = line.match(/^(#{1,6})\s+(.+)$/);
        if (heading) {
          flushList();
          const element = document.createElement("h" + heading[1].length);
          element.textContent = heading[2];
          container.append(element);
        } else if (/^\s*[-*]\s+/.test(line)) {
          if (!list) list = document.createElement("ul");
          const item = document.createElement("li");
          item.textContent = line.replace(/^\s*[-*]\s+/, "");
          list.append(item);
        } else if (line.trim()) {
          flushList();
          const paragraph = document.createElement("p");
          paragraph.textContent = line;
          container.append(paragraph);
        } else {
          flushList();
        }
      }
      flushList();
      if (codeLines) {
        const pre = document.createElement("pre");
        pre.textContent = codeLines.join("\n");
        container.append(pre);
      }
    }
    function renderStagedFiles() {
      stagedFileList.replaceChildren();
      for (const change of stagedFiles) {
        const row = document.createElement("li");
        const label = document.createElement("span");
        label.textContent = change.mode + " · " + change.path;
        const remove = document.createElement("button");
        remove.type = "button";
        remove.textContent = "Unstage";
        remove.addEventListener("click", () => {
          stagedFiles = stagedFiles.filter((entry) => entry.path !== change.path);
          renderStagedFiles();
          invalidateFilePreview();
        });
        row.append(label, document.createTextNode(" "), remove);
        stagedFileList.append(row);
      }
      if (!stagedFiles.length) {
        const empty = document.createElement("li");
        empty.textContent = "No staged files.";
        stagedFileList.append(empty);
      }
      previewFileChange.disabled = stagedFiles.length === 0 || !commitMessage.value.trim();
    }
    function invalidateFilePreview() {
      filePreviewId = "";
      fileReview.hidden = true;
      fileDiff.hidden = true;
      confirmFileReview.checked = false;
      confirmFileCommit.disabled = true;
    }
    async function runRepositorySearch() {
      const repository = repositoryBrowser.value;
      repoSearchResults.replaceChildren();
      repoSearchStatus.textContent = "Searching GitHub code…";
      runRepoSearchButton.disabled = true;
      try {
        const query = new URLSearchParams({
          repository,
          query: repoSearchQuery.value,
          mode: repoSearchMode.value,
          branch: browseBranch.value,
        });
        const result = await request("/api/github/search?" + query);
        for (const match of result.results) {
          const row = document.createElement("li");
          const open = document.createElement("button");
          open.type = "button";
          open.className = "repo-file-link";
          open.textContent = match.path;
          open.addEventListener("click", () => openRepositoryFile(repository, match.path, match.branch));
          row.append(open);
          if (match.snippet) {
            const snippet = document.createElement("small");
            snippet.textContent = " · " + match.snippet;
            row.append(snippet);
          }
          repoSearchResults.append(row);
        }
        repoSearchStatus.textContent = result.results.length + " shown of " + result.total +
          (result.mode === "content" ? " · scanned " + result.scannedFiles + " files" : "") +
          (result.truncated ? " · results may be incomplete due to the scan/result limit" : "") + ".";
      } catch (error) {
        repoSearchStatus.textContent = error.message;
      } finally {
        runRepoSearchButton.disabled = false;
      }
    }
    async function loadCommitHistory() {
      commitHistory.replaceChildren();
      try {
        const query = new URLSearchParams({ repository: repositoryBrowser.value, branch: historyBranch.value, limit: "30" });
        const commits = await request("/api/github/history?" + query);
        for (const commit of commits) {
          const row = document.createElement("li");
          const link = document.createElement("a");
          link.href = commit.url;
          link.target = "_blank";
          link.rel = "noopener noreferrer";
          link.textContent = commit.message || commit.sha.slice(0, 7);
          const meta = document.createElement("span");
          meta.textContent = " · " + commit.author + (commit.date ? " · " + new Date(commit.date).toLocaleString() : "");
          row.append(link, meta);
          commitHistory.append(row);
        }
        if (!commits.length) commitHistory.textContent = "No commits returned.";
      } catch (error) {
        commitHistory.textContent = error.message;
      }
    }
    async function compareSelectedBranches() {
      compareResults.replaceChildren();
      compareStatus.textContent = "Comparing branches…";
      compareBranchesButton.disabled = true;
      try {
        const query = new URLSearchParams({
          repository: repositoryBrowser.value,
          base: compareBase.value,
          head: compareHead.value,
        });
        const result = await request("/api/github/compare?" + query);
        compareStatus.textContent = result.head + " is " + result.aheadBy + " commits ahead and " +
          result.behindBy + " behind " + result.base + " · " + result.status +
          (result.filesTruncated ? " · showing first 50 files" : "");
        for (const file of result.files) {
          const section = document.createElement("section");
          const heading = document.createElement("h4");
          heading.textContent = file.status + " · " + file.path + " · +" + file.additions + " / -" + file.deletions;
          section.append(heading);
          const patch = document.createElement("pre");
          patch.className = "diff-view";
          patch.textContent = file.patch || "No text patch available.";
          if (file.patchTruncated) patch.textContent += "\n… patch truncated";
          section.append(patch);
          compareResults.append(section);
        }
      } catch (error) {
        compareStatus.textContent = error.message;
      } finally {
        compareBranchesButton.disabled = false;
      }
    }
    async function loadPullRequestDetails(item) {
      pullDetails.hidden = false;
      pullDetailsTitle.textContent = item.repository + "#" + item.number + " · " + item.title;
      pullDetailsStatus.textContent = "Loading reviews and checks…";
      pullDetailsSummary.replaceChildren();
      pullDetailsReviews.replaceChildren();
      pullDetailsChecks.replaceChildren();
      try {
        const query = new URLSearchParams({ repository: item.repository, number: String(item.number) });
        const details = await request("/api/github/pulls/details?" + query);
        pullDetailsStatus.textContent = "";
        const summary = document.createElement("p");
        summary.textContent = details.state + (details.draft ? " · draft" : "") +
          (details.merged ? " · merged" : "") + " · " + details.head + " → " + details.base +
          " · " + details.changedFiles + " files · +" + details.additions + " / -" + details.deletions +
          " · mergeable: " + String(details.mergeable) + " · combined checks: " + details.combinedStatus;
        pullDetailsSummary.append(summary);
        for (const review of details.reviews) {
          const row = document.createElement("li");
          row.textContent = review.user + " · " + review.state +
            (review.submittedAt ? " · " + new Date(review.submittedAt).toLocaleString() : "");
          pullDetailsReviews.append(row);
        }
        for (const check of details.checks) {
          const row = document.createElement("li");
          row.textContent = check.name + " · " + check.status + (check.conclusion ? " · " + check.conclusion : "");
          pullDetailsChecks.append(row);
        }
        if (!details.reviews.length) pullDetailsReviews.textContent = "No reviews returned.";
        if (!details.checks.length) pullDetailsChecks.textContent = "No checks returned.";
        pullDetails.scrollIntoView({ behavior: "smooth", block: "nearest" });
      } catch (error) {
        pullDetailsStatus.textContent = error.message;
      }
    }
    function startNewFile() {
      const filename = window.prompt("Enter a file name (relative to the current folder):");
      if (filename === null) return;
      const cleanName = filename.trim();
      if (!cleanName || cleanName.includes("/") || cleanName.includes("\\") || cleanName === "." || cleanName === "..") {
        fileWorkflowStatus.textContent = "Enter a file name without folder separators.";
        return;
      }
      const branch = browseBranch.value;
      const folder = breadcrumbs.length > 1 ? Array.from(breadcrumbs.querySelectorAll("button")).slice(1).map((button) => button.textContent).join("/") : "";
      activeFile = { repository: repositoryBrowser.value, path: [folder, cleanName].filter(Boolean).join("/"), branch, sha: null, mode: "create" };
      fileContent.hidden = false;
      repoFilePreview.hidden = true;
      fileTitle.textContent = activeFile.repository + " · new file " + activeFile.path + " · " + branch;
      fileContent.value = "";
      fileContent.readOnly = false;
      enableEditing.disabled = true;
      enableEditing.textContent = "New file";
      commitMessage.disabled = false;
      if (!stagedFiles.length) commitMessage.value = "";
      stageFileChange.disabled = false;
      stageFileChange.textContent = /\.(md|txt)$/i.test(cleanName) ? "Quick stage .txt/.md" : "Stage file";
      renderStagedFiles();
      fileWorkflowStatus.textContent = "Create a text file, stage it, then review and confirm the commit.";
      fileReview.hidden = true;
      fileDiff.hidden = true;
      fileWorkspace.hidden = false;
      fileContent.focus();
    }
    function showDiff(container, oldContent, newContent) {
      container.replaceChildren();
      const oldLines = oldContent.split("\n");
      const newLines = newContent.split("\n");
      let prefix = 0;
      while (prefix < oldLines.length && prefix < newLines.length && oldLines[prefix] === newLines[prefix]) prefix += 1;
      let suffix = 0;
      while (suffix < oldLines.length - prefix && suffix < newLines.length - prefix &&
        oldLines[oldLines.length - 1 - suffix] === newLines[newLines.length - 1 - suffix]) suffix += 1;
      const addLine = (text, className) => {
        const line = document.createElement("div");
        line.className = className || "";
        line.textContent = text;
        container.append(line);
      };
      if (!oldContent && !newContent) {
        addLine("(empty file)", "");
        return;
      }
      for (let index = 0; index < prefix; index += 1) addLine("  " + oldLines[index], "");
      for (const line of oldLines.slice(prefix, oldLines.length - suffix)) addLine("- " + line, "diff-removed");
      for (const line of newLines.slice(prefix, newLines.length - suffix)) addLine("+ " + line, "diff-added");
      if (suffix) {
        for (const line of oldLines.slice(oldLines.length - suffix)) addLine("  " + line, "");
      }
    }
    function renderTrackerData(data) {
      cachedTrackerData = data;
      dashboardCounts.replaceChildren();
      const countGroups = [
        ["All items", data.counts.total],
        ["Open", data.counts.byStatus.open],
        ["In progress", data.counts.byStatus.in_progress],
        ["Done", data.counts.byStatus.done],
        ["Tasks", data.counts.byType.task],
        ["Notes", data.counts.byType.note],
        ["Issues", data.counts.byType.issue],
        ["Pull requests", data.counts.byType.pull_request],
        ["High priority", data.counts.byPriority.high],
      ];
      for (const [label, value] of countGroups) {
        const card = document.createElement("div");
        card.className = "tracker-card";
        const number = document.createElement("strong");
        number.textContent = Number(value || 0).toLocaleString();
        card.append(number, document.createTextNode(label));
        dashboardCounts.append(card);
      }
      const renderTable = (container, headings, rows, emptyText) => {
        container.replaceChildren();
        if (!rows.length) {
          container.textContent = emptyText;
          return;
        }
        const table = document.createElement("table");
        table.className = "tracker-table";
        const head = document.createElement("thead");
        const headerRow = document.createElement("tr");
        for (const heading of headings) {
          const cell = document.createElement("th");
          cell.scope = "col";
          cell.textContent = heading;
          headerRow.append(cell);
        }
        head.append(headerRow);
        const body = document.createElement("tbody");
        for (const row of rows) {
          const tr = document.createElement("tr");
          for (const value of row) {
            const cell = document.createElement("td");
            cell.textContent = String(value ?? "—");
            tr.append(cell);
          }
          body.append(tr);
        }
        table.append(head, body);
        container.append(table);
      };
      renderTable(activityTrackers,
        ["Month", "Commits", "Issues opened", "PRs opened"],
        data.activity.map((entry) => [
          entry.period,
          (entry.truncated ? "≥" : "") + Number(entry.commits || 0).toLocaleString(),
          (entry.truncated ? "≥" : "") + Number(entry.issues || 0).toLocaleString(),
          (entry.truncated ? "≥" : "") + Number(entry.pullRequests || 0).toLocaleString(),
        ]),
        "Refresh GitHub numbers to load recent activity.");
      renderTable(repositoryMetrics,
        ["Repository", "Stars", "Forks", "Open issues/PRs", "Watchers", "Language"],
        data.repositoryMetrics.map((entry) => [
          entry.repository,
          Number(entry.stars || 0).toLocaleString(),
          Number(entry.forks || 0).toLocaleString(),
          Number(entry.openIssues || 0).toLocaleString(),
          Number(entry.watchers || 0).toLocaleString(),
          entry.language || "—",
        ]),
        "Refresh GitHub numbers to load repository metrics.");
      customTrackers.replaceChildren();
      if (!data.custom.length) {
        const empty = document.createElement("li");
        empty.textContent = "No custom counters yet.";
        customTrackers.append(empty);
      }
      for (const tracker of data.custom) {
        const row = document.createElement("li");
        const details = document.createElement("span");
        details.textContent = tracker.name + ": " + tracker.value + (tracker.unit ? " " + tracker.unit : "") +
          (tracker.target === null ? "" : " / target " + tracker.target + (tracker.unit ? " " + tracker.unit : ""));
        const edit = document.createElement("button");
        edit.type = "button";
        edit.textContent = "Edit";
        edit.addEventListener("click", () => editTrackerRow(tracker, row));
        const remove = document.createElement("button");
        remove.type = "button";
        remove.textContent = "Remove";
        remove.addEventListener("click", async () => {
          if (!window.confirm("Remove the custom counter “" + tracker.name + "”?")) return;
          try {
            await request("/api/trackers/custom/" + encodeURIComponent(tracker.id), { method: "DELETE" });
            renderTrackerData(await request("/api/trackers"));
          } catch (error) {
            trackerStatus.textContent = error.message;
          }
        });
        row.append(details, document.createTextNode(" "), edit, document.createTextNode(" "), remove);
        customTrackers.append(row);
      }
      trackerStatus.textContent = data.updatedAt
        ? "GitHub numbers refreshed " + new Date(data.updatedAt).toLocaleString() +
          ". Activity values marked ≥ are capped at 300 events per selected repository."
        : "Dashboard counts are current. Refresh GitHub numbers to load activity and repository metrics.";
    }
    function editTrackerRow(tracker, row) {
      row.replaceChildren();
      const form = document.createElement("form");
      for (const [name, labelText, value] of [
        ["name", "Name", tracker.name],
        ["value", "Current", tracker.value],
        ["target", "Target", tracker.target ?? ""],
        ["unit", "Unit", tracker.unit],
      ]) {
        const label = document.createElement("label");
        label.textContent = labelText;
        const input = document.createElement("input");
        input.name = name;
        input.value = value;
        if (name === "value" || name === "target") input.type = "number";
        input.step = "any";
        label.append(input);
        form.append(label);
      }
      const save = document.createElement("button");
      save.type = "submit";
      save.textContent = "Save";
      const cancel = document.createElement("button");
      cancel.type = "button";
      cancel.textContent = "Cancel";
      cancel.addEventListener("click", () => renderTrackerData(cachedTrackerData));
      form.append(save, cancel);
      form.addEventListener("submit", async (event) => {
        event.preventDefault();
        const values = Object.fromEntries(new FormData(form).entries());
        try {
          await request("/api/trackers/custom/" + encodeURIComponent(tracker.id), {
            method: "PATCH",
            body: JSON.stringify(values),
          });
          renderTrackerData(await request("/api/trackers"));
        } catch (error) {
          trackerStatus.textContent = error.message;
        }
      });
      row.append(form);
    }
    async function refresh() {
      const [dashboardItems, connection, repositories, trackerData] = await Promise.all([
        request("/api/items"),
        request("/api/github"),
        request("/api/github/repositories"),
        request("/api/trackers"),
      ]);
      items = dashboardItems;
      renderTrackerData(trackerData);
      if (connection.connected) {
        githubState.textContent = connection.lastSynced
          ? "Connected as @" + connection.login + " · synced " + new Date(connection.lastSynced).toLocaleString()
          : connection.login ? "Connected as @" + connection.login + " · refresh to load work" : "GitHub connected · refresh to load work";
      } else {
        githubState.textContent = "GitHub access is not available to this extension.";
      }
      renderRepositories(repositories);
      render();
    }
    githubRefresh.addEventListener("click", async () => {
      githubRefresh.disabled = true;
      githubRefresh.textContent = "Refreshing…";
      message.textContent = "";
      try {
        const result = await request("/api/github/sync", { method: "POST", body: "{}" });
        await refresh();
        message.textContent = "Loaded " + result.count + " GitHub items for @" + result.login + ".";
      } catch (error) {
        message.textContent = error.message;
      } finally {
        githubRefresh.disabled = false;
        githubRefresh.textContent = "Refresh GitHub";
      }
    });
    loadRepositoriesButton.addEventListener("click", async () => {
      loadRepositoriesButton.disabled = true;
      repositoryStatus.textContent = "Loading repositories…";
      try {
        const repositories = await request("/api/github/repositories/sync", { method: "POST", body: "{}" });
        renderRepositories(repositories);
        repositoryStatus.textContent = repositories.repositories.length + " repositories loaded.";
      } catch (error) {
        repositoryStatus.textContent = error.message;
      } finally {
        loadRepositoriesButton.disabled = false;
      }
    });
    saveRepositoriesButton.addEventListener("click", async () => {
      saveRepositoriesButton.disabled = true;
      repositoryStatus.textContent = "Saving selection…";
      try {
        const selected = Array.from(repositoryPicker.selectedOptions, (option) => option.value);
        const cache = await request("/api/github/selection", {
          method: "POST",
          body: JSON.stringify({ repositories: selected }),
        });
        renderRepositories(cache);
      } catch (error) {
        repositoryStatus.textContent = error.message;
      } finally {
        saveRepositoriesButton.disabled = false;
      }
    });
    refreshTrackersButton.addEventListener("click", async () => {
      refreshTrackersButton.disabled = true;
      trackerStatus.textContent = "Refreshing GitHub activity and repository metrics…";
      try {
        renderTrackerData(await request("/api/trackers/refresh", { method: "POST", body: "{}" }));
      } catch (error) {
        trackerStatus.textContent = error.message;
      } finally {
        refreshTrackersButton.disabled = false;
      }
    });
    customTrackerForm.addEventListener("submit", async (event) => {
      event.preventDefault();
      const tracker = Object.fromEntries(new FormData(customTrackerForm).entries());
      try {
        await request("/api/trackers/custom", { method: "POST", body: JSON.stringify(tracker) });
        customTrackerForm.reset();
        renderTrackerData(await request("/api/trackers"));
      } catch (error) {
        trackerStatus.textContent = error.message;
      }
    });
    loadIssueOptionsButton.addEventListener("click", async () => {
      loadIssueOptionsButton.disabled = true;
      issueCreateStatus.textContent = "Loading repository assignees and milestones…";
      try {
        const query = new URLSearchParams({ repository: repositoryBrowser.value });
        const options = await request("/api/github/issues/options?" + query);
        newIssueAssignees.replaceChildren();
        for (const assignee of options.assignees) {
          const option = document.createElement("option");
          option.value = assignee.login;
          option.textContent = assignee.name + " (@" + assignee.login + ")";
          newIssueAssignees.append(option);
        }
        newIssueMilestone.replaceChildren();
        const noMilestone = document.createElement("option");
        noMilestone.value = "";
        noMilestone.textContent = "No milestone";
        newIssueMilestone.append(noMilestone);
        for (const milestone of options.milestones) {
          const option = document.createElement("option");
          option.value = String(milestone.number);
          option.textContent = "#" + milestone.number + " · " + milestone.title;
          newIssueMilestone.append(option);
        }
        issueCreateStatus.textContent = options.assignees.length + " assignees and " +
          options.milestones.length + " open milestones loaded.";
      } catch (error) {
        issueCreateStatus.textContent = error.message;
      } finally {
        loadIssueOptionsButton.disabled = false;
      }
    });
    function invalidateIssueCreatePreview() {
      issueCreatePreviewId = "";
      issueCreateReview.hidden = true;
      confirmIssueCreateReview.checked = false;
      confirmIssueCreateButton.disabled = true;
    }
    for (const control of [newIssueTitle, newIssueBody, newIssueAssignees, newIssueMilestone]) {
      control.addEventListener("input", invalidateIssueCreatePreview);
      control.addEventListener("change", invalidateIssueCreatePreview);
    }
    previewIssueCreateButton.addEventListener("click", async () => {
      issueCreateStatus.textContent = "Preparing issue review…";
      previewIssueCreateButton.disabled = true;
      try {
        const preview = await request("/api/github/issues/create/preview", {
          method: "POST",
          body: JSON.stringify({
            repository: repositoryBrowser.value,
            title: newIssueTitle.value,
            body: newIssueBody.value,
            assignees: Array.from(newIssueAssignees.selectedOptions, (option) => option.value),
            milestone: newIssueMilestone.value,
          }),
        });
        issueCreatePreviewId = preview.confirmationId;
        const assignees = preview.assignees.length ? " · assignees: @" + preview.assignees.join(", @") : "";
        issueCreateSummary.textContent = preview.repository + " · " + preview.title + assignees +
          (preview.milestone ? " · milestone #" + preview.milestone : "") +
          (preview.body ? "\n\n" + preview.body : "");
        issueCreateReview.hidden = false;
        issueCreateStatus.textContent = "Review the full issue details before creating it.";
      } catch (error) {
        issueCreateStatus.textContent = error.message;
      } finally {
        previewIssueCreateButton.disabled = false;
      }
    });
    confirmIssueCreateReview.addEventListener("change", () => {
      confirmIssueCreateButton.disabled = !confirmIssueCreateReview.checked || !issueCreatePreviewId;
    });
    confirmIssueCreateButton.addEventListener("click", async () => {
      if (!confirmIssueCreateReview.checked || !issueCreatePreviewId) return;
      confirmIssueCreateButton.disabled = true;
      issueCreateStatus.textContent = "Creating issue…";
      try {
        const created = await request("/api/github/issues/create", {
          method: "POST",
          body: JSON.stringify({ confirmationId: issueCreatePreviewId }),
        });
        issueCreatePreviewId = "";
        issueCreateReview.hidden = true;
        issueCreateStatus.replaceChildren();
        const link = document.createElement("a");
        link.href = created.url;
        link.target = "_blank";
        link.rel = "noopener noreferrer";
        link.textContent = "Created #" + created.number + ": " + created.title;
        issueCreateStatus.append(link);
      } catch (error) {
        issueCreateStatus.textContent = error.message;
      } finally {
        confirmIssueCreateButton.disabled = true;
      }
    });
    repositoryBrowser.addEventListener("change", async () => {
      activeFile = null;
      fileWorkspace.hidden = true;
      invalidateIssueCreatePreview();
      repoSearchResults.replaceChildren();
      repoSearchStatus.textContent = "";
      newIssueAssignees.replaceChildren();
      newIssueMilestone.replaceChildren();
      const noMilestone = document.createElement("option");
      noMilestone.value = "";
      noMilestone.textContent = "No milestone";
      newIssueMilestone.append(noMilestone);
      issueCreateStatus.textContent = "";
      await loadRepositoryBranches(repositoryBrowser.value);
      loadRepositoryFiles(repositoryBrowser.value, "", browseBranch.value);
    });
    browseBranch.addEventListener("change", () => {
      activeFile = null;
      fileWorkspace.hidden = true;
      loadRepositoryFiles(repositoryBrowser.value, "", browseBranch.value);
    });
    commitBranch.addEventListener("change", () => {
      updateNewBranchOptions();
      invalidateFilePreview();
    });
    newBranchBase.addEventListener("change", () => {
      invalidateFilePreview();
    });
    newFileButton.addEventListener("click", startNewFile);
    enableEditing.addEventListener("click", () => {
      if (!activeFile || activeFile.mode !== "edit") return;
      fileContent.readOnly = false;
      enableEditing.disabled = true;
      commitMessage.disabled = false;
      stageFileChange.disabled = false;
      stageFileChange.textContent = "Stage file";
      fileWorkflowStatus.textContent = "Edit the file, then stage it for the reviewed commit.";
      fileContent.focus();
    });
    stageFileChange.addEventListener("click", () => {
      if (!activeFile || fileContent.readOnly) return;
      const staged = {
        repository: activeFile.repository,
        path: activeFile.path,
        content: fileContent.value,
        mode: activeFile.mode,
        baseSha: activeFile.sha,
        branch: activeFile.branch,
      };
      stagedFiles = [...stagedFiles.filter((entry) => entry.path !== staged.path), staged];
      renderStagedFiles();
      invalidateFilePreview();
      fileWorkflowStatus.textContent = staged.mode + " " + staged.path + " staged.";
    });
    previewFileChange.addEventListener("click", async () => {
      if (!stagedFiles.length) return;
      previewFileChange.disabled = true;
      fileWorkflowStatus.textContent = "Preparing diff preview…";
      fileReview.hidden = true;
      filePreviewId = "";
      confirmFileReview.checked = false;
      confirmFileCommit.disabled = true;
      try {
        const creatingBranch = commitBranch.value === "__new_branch__";
        const baseBranch = creatingBranch ? newBranchBase.value : commitBranch.value;
        if (stagedFiles.some((change) => change.repository !== repositoryBrowser.value)) {
          throw new Error("All staged files must belong to the selected repository.");
        }
        if (stagedFiles.some((change) => change.branch !== baseBranch)) {
          throw new Error("All staged files must come from the selected commit base branch.");
        }
        const preview = await request("/api/github/files/preview", {
          method: "POST",
          body: JSON.stringify({
            repository: repositoryBrowser.value,
            changes: stagedFiles.map(({ path, content, mode, baseSha }) => ({ path, content, mode, baseSha })),
            commitMessage: commitMessage.value,
            branch: baseBranch,
            baseBranch,
            newBranchName: creatingBranch ? newBranchName.value : "",
          }),
        });
        filePreviewId = preview.confirmationId;
        fileDiff.replaceChildren();
        for (const change of preview.changes) {
          const heading = document.createElement("h4");
          heading.textContent = change.mode + " · " + change.path;
          fileDiff.append(heading);
          const diff = document.createElement("div");
          diff.className = "diff-view";
          showDiff(diff, change.oldContent, change.content);
          fileDiff.append(diff);
        }
        fileDiff.hidden = false;
        fileReview.hidden = false;
        fileWorkflowStatus.textContent = "Review " + preview.changes.length + " file(s) for " + preview.repository +
          " on " + preview.branch + ". Preview expires in 10 minutes.";
      } catch (error) {
        fileWorkflowStatus.textContent = error.message;
      } finally {
        previewFileChange.disabled = stagedFiles.length === 0;
      }
    });
    confirmFileReview.addEventListener("change", () => {
      confirmFileCommit.disabled = !confirmFileReview.checked || !filePreviewId;
    });
    confirmFileCommit.addEventListener("click", async () => {
      if (!confirmFileReview.checked || !filePreviewId) return;
      confirmFileCommit.disabled = true;
      fileWorkflowStatus.textContent = "Committing…";
      try {
        const result = await request("/api/github/files/commit", {
          method: "POST",
          body: JSON.stringify({ confirmationId: filePreviewId }),
        });
        filePreviewId = "";
        stagedFiles = [];
        renderStagedFiles();
        fileReview.hidden = true;
        const committedPath = result.paths[0];
        const parentPath = committedPath.split("/").slice(0, -1).join("/");
        await loadRepositoryBranches(result.repository);
        commitBranch.value = result.branch;
        browseBranch.value = result.branch;
        await loadRepositoryFiles(result.repository, parentPath, result.branch);
        await openRepositoryFile(result.repository, committedPath, result.branch);
        fileWorkflowStatus.textContent = "Committed to " + result.repository + " · " + result.branch + " · " + result.commitSha;
        if (result.commitUrl) {
          const link = document.createElement("a");
          link.href = result.commitUrl;
          link.target = "_blank";
          link.rel = "noopener noreferrer";
          link.textContent = "Open commit";
          fileWorkflowStatus.append(" · ", link);
        }
        await loadRepositoryBranches(result.repository);
      } catch (error) {
        fileWorkflowStatus.textContent = error.message;
      } finally {
        confirmFileCommit.disabled = true;
      }
    });
    fileContent.addEventListener("input", () => {
      if (activeFile) {
        stagedFiles = stagedFiles.filter((entry) => entry.path !== activeFile.path);
        renderStagedFiles();
        renderFilePreview({ path: activeFile.path, content: fileContent.value });
      }
      invalidateFilePreview();
    });
    commitMessage.addEventListener("input", () => {
      renderStagedFiles();
      invalidateFilePreview();
    });
    newBranchName.addEventListener("input", () => {
      invalidateFilePreview();
    });
    runRepoSearchButton.addEventListener("click", runRepositorySearch);
    repoSearchQuery.addEventListener("keydown", (event) => {
      if (event.key === "Enter") {
        event.preventDefault();
        runRepositorySearch();
      }
    });
    loadCommitHistoryButton.addEventListener("click", loadCommitHistory);
    compareBranchesButton.addEventListener("click", compareSelectedBranches);
    for (const control of [pullTitle, pullBody, pullHead, pullBase]) {
      control.addEventListener("input", invalidatePullPreview);
      control.addEventListener("change", invalidatePullPreview);
    }
    function invalidatePullPreview() {
      pullPreviewId = "";
      pullRequestReview.hidden = true;
      confirmPullReview.checked = false;
      confirmPullCreate.disabled = true;
    }
    previewPullRequestButton.addEventListener("click", async () => {
      const repository = repositoryBrowser.value;
      pullRequestStatus.textContent = "Preparing pull request review…";
      previewPullRequestButton.disabled = true;
      try {
        const preview = await request("/api/github/pulls/preview", {
          method: "POST",
          body: JSON.stringify({
            repository,
            title: pullTitle.value,
            body: pullBody.value,
            head: pullHead.value,
            base: pullBase.value,
          }),
        });
        pullPreviewId = preview.confirmationId;
        pullRequestSummary.textContent = preview.title + " · " + preview.repository + ":" + preview.head + " → " + preview.base +
          (preview.body ? "\n\n" + preview.body : "");
        pullRequestReview.hidden = false;
        pullRequestStatus.textContent = "Review the details before creating the pull request. Preview expires in 10 minutes.";
      } catch (error) {
        pullRequestStatus.textContent = error.message;
      } finally {
        previewPullRequestButton.disabled = false;
      }
    });
    confirmPullReview.addEventListener("change", () => {
      confirmPullCreate.disabled = !confirmPullReview.checked || !pullPreviewId;
    });
    confirmPullCreate.addEventListener("click", async () => {
      if (!confirmPullReview.checked || !pullPreviewId) return;
      confirmPullCreate.disabled = true;
      pullRequestStatus.textContent = "Creating pull request…";
      try {
        const result = await request("/api/github/pulls/create", {
          method: "POST",
          body: JSON.stringify({ confirmationId: pullPreviewId }),
        });
        pullPreviewId = "";
        pullRequestReview.hidden = true;
        pullRequestStatus.replaceChildren();
        const link = document.createElement("a");
        link.href = result.url;
        link.target = "_blank";
        link.rel = "noopener noreferrer";
        link.textContent = "Created #" + result.number + ": " + result.title;
        pullRequestStatus.append(link);
      } catch (error) {
        pullRequestStatus.textContent = error.message;
      } finally {
        confirmPullCreate.disabled = true;
      }
    });
    issueOperation.addEventListener("change", () => {
      const stateOperation = issueOperation.value === "set_state";
      const labelOperation = issueOperation.value === "add_label" || issueOperation.value === "remove_label";
      issueStateLabel.hidden = !stateOperation;
      issueValueLabel.hidden = stateOperation;
      issueValueLabel.querySelector("textarea").placeholder = labelOperation ? "Label name" : "Write a comment";
      issueValueLabel.querySelector("textarea").setAttribute("aria-label", labelOperation ? "Label name" : "Comment");
      issueValue.value = "";
      invalidateIssuePreview();
    });
    function invalidateIssuePreview() {
      issuePreviewId = "";
      issueUpdateReview.hidden = true;
      confirmIssueReview.checked = false;
      confirmIssueUpdate.disabled = true;
    }
    issueValue.addEventListener("input", invalidateIssuePreview);
    issueState.addEventListener("change", invalidateIssuePreview);
    previewIssueUpdateButton.addEventListener("click", async () => {
      if (!selectedGitHubItem) return;
      issueUpdateStatus.textContent = "Preparing update review…";
      previewIssueUpdateButton.disabled = true;
      try {
        const preview = await request("/api/github/issues/preview", {
          method: "POST",
          body: JSON.stringify({
            repository: selectedGitHubItem.repository,
            number: selectedGitHubItem.number,
            operation: issueOperation.value,
            value: issueOperation.value === "set_state" ? issueState.value : issueValue.value,
          }),
        });
        issuePreviewId = preview.confirmationId;
        issueUpdateSummary.textContent = preview.summary;
        issueUpdateDetails.textContent = preview.details;
        issueUpdateReview.hidden = false;
        issueUpdateStatus.textContent = "Review the update before applying it. Preview expires in 10 minutes.";
      } catch (error) {
        issueUpdateStatus.textContent = error.message;
      } finally {
        previewIssueUpdateButton.disabled = false;
      }
    });
    confirmIssueReview.addEventListener("change", () => {
      confirmIssueUpdate.disabled = !confirmIssueReview.checked || !issuePreviewId;
    });
    confirmIssueUpdate.addEventListener("click", async () => {
      if (!confirmIssueReview.checked || !issuePreviewId) return;
      confirmIssueUpdate.disabled = true;
      issueUpdateStatus.textContent = "Applying update…";
      try {
        await request("/api/github/issues/apply", {
          method: "POST",
          body: JSON.stringify({ confirmationId: issuePreviewId }),
        });
        issuePreviewId = "";
        issueUpdateReview.hidden = true;
        issueUpdateStatus.textContent = "Update applied. Refresh GitHub work items to see the latest state.";
      } catch (error) {
        issueUpdateStatus.textContent = error.message;
      } finally {
        confirmIssueUpdate.disabled = true;
      }
    });
    document.querySelectorAll("[data-filter]").forEach((button) => button.addEventListener("click", () => {
      filter = button.dataset.filter;
      document.querySelectorAll("[data-filter]").forEach((entry) => entry.setAttribute("aria-pressed", String(entry === button)));
      render();
    }));
    document.querySelector("#new-item").addEventListener("submit", async (event) => {
      event.preventDefault();
      message.textContent = "";
      const form = event.currentTarget;
      const data = new FormData(form);
      const item = Object.fromEntries(data.entries());
      try {
        await request("/api/items", { method: "POST", body: JSON.stringify(item) });
        form.reset();
        await refresh();
      } catch (error) { message.textContent = error.message; }
    });
    renderStagedFiles();
    refresh().catch((error) => { message.textContent = error.message; });
  </script>
</body>
</html>`;

function sendJson(response, status, value) {
    response.writeHead(status, {
        "Content-Type": "application/json; charset=utf-8",
        "Cache-Control": "no-store",
        "X-Content-Type-Options": "nosniff",
    });
    response.end(JSON.stringify(value));
}

async function handleRequest(request, response, { origin, csrfToken }) {
    const url = new URL(request.url, "http://127.0.0.1");
    if (["POST", "PUT", "PATCH", "DELETE"].includes(request.method) &&
        (request.headers.origin !== origin || request.headers["x-copilot-csrf"] !== csrfToken)) {
        sendJson(response, 403, { error: "Request origin or confirmation token is invalid." });
        return;
    }
    if (request.method === "GET" && url.pathname === "/") {
        response.writeHead(200, {
            "Content-Type": "text/html; charset=utf-8",
            "Cache-Control": "no-store",
            "X-Content-Type-Options": "nosniff",
            "Referrer-Policy": "no-referrer",
        });
        response.end(page.replace("__CSRF_TOKEN__", csrfToken));
        return;
    }
    if (url.pathname.startsWith("/api/")) {
        try {
            await getGitHubIdentity();
        } catch (error) {
            sendJson(response, error.statusCode || 503, { error: error.message });
            return;
        }
    }
    if (request.method === "GET" && url.pathname === "/api/items") {
        sendJson(response, 200, await listItems());
        return;
    }
    if (request.method === "GET" && url.pathname === "/api/github") {
        const identity = await getGitHubIdentity();
        const cache = await readGitHubCache();
        sendJson(response, 200, {
            connected: true,
            login: identity.login,
            lastSynced: cache.lastSynced,
        });
        return;
    }
    if (request.method === "GET" && url.pathname === "/api/github/repositories") {
        sendJson(response, 200, await readRepositoryCache());
        return;
    }
    if (request.method === "POST" && url.pathname === "/api/github/repositories/sync") {
        sendJson(response, 200, await loadRepositories());
        return;
    }
    if (request.method === "POST" && url.pathname === "/api/github/selection") {
        const body = await readRequestBody(request);
        sendJson(response, 200, await saveRepositorySelection(body?.repositories));
        return;
    }
    if (request.method === "GET" && url.pathname === "/api/github/tree") {
        sendJson(response, 200, await getRepositoryFiles(
            url.searchParams.get("repository"),
            url.searchParams.get("path") ?? "",
            url.searchParams.get("branch") ?? "",
        ));
        return;
    }
    if (request.method === "GET" && url.pathname === "/api/github/branches") {
        sendJson(response, 200, await getRepositoryBranches(url.searchParams.get("repository"), true));
        return;
    }
    if (request.method === "GET" && url.pathname === "/api/github/file") {
        sendJson(response, 200, await getRepositoryFile(
            url.searchParams.get("repository"),
            url.searchParams.get("path"),
            url.searchParams.get("branch"),
        ));
        return;
    }
    if (request.method === "GET" && url.pathname === "/api/github/preview") {
        sendJson(response, 200, await getRepositoryPreview(
            url.searchParams.get("repository"),
            url.searchParams.get("path"),
            url.searchParams.get("branch"),
        ));
        return;
    }
    if (request.method === "GET" && url.pathname === "/api/github/search") {
        sendJson(response, 200, await searchRepository(
            url.searchParams.get("repository"),
            url.searchParams.get("query"),
            url.searchParams.get("mode") ?? "content",
            url.searchParams.get("branch") ?? "",
        ));
        return;
    }
    if (request.method === "GET" && url.pathname === "/api/github/history") {
        sendJson(response, 200, await getCommitHistory(
            url.searchParams.get("repository"),
            url.searchParams.get("branch"),
            url.searchParams.get("limit"),
        ));
        return;
    }
    if (request.method === "GET" && url.pathname === "/api/github/compare") {
        sendJson(response, 200, await compareBranches(
            url.searchParams.get("repository"),
            url.searchParams.get("base"),
            url.searchParams.get("head"),
        ));
        return;
    }
    if (request.method === "GET" && url.pathname === "/api/github/pulls/details") {
        sendJson(response, 200, await getPullRequestDetails(
            url.searchParams.get("repository"),
            Number(url.searchParams.get("number")),
        ));
        return;
    }
    if (request.method === "GET" && url.pathname === "/api/github/issues/options") {
        sendJson(response, 200, await getIssueCreationOptions(url.searchParams.get("repository")));
        return;
    }
    if (request.method === "POST" && url.pathname === "/api/github/files/preview") {
        sendJson(response, 200, await previewFileCommit(await readRequestBody(request)));
        return;
    }
    if (request.method === "POST" && url.pathname === "/api/github/files/commit") {
        const body = await readRequestBody(request);
        sendJson(response, 200, await commitFileChange(body?.confirmationId));
        return;
    }
    if (request.method === "POST" && url.pathname === "/api/github/issues/preview") {
        sendJson(response, 200, await previewIssueUpdate(await readRequestBody(request)));
        return;
    }
    if (request.method === "POST" && url.pathname === "/api/github/issues/apply") {
        const body = await readRequestBody(request);
        sendJson(response, 200, await applyIssueUpdate(body?.confirmationId));
        return;
    }
    if (request.method === "POST" && url.pathname === "/api/github/issues/create/preview") {
        sendJson(response, 200, await previewIssueCreation(await readRequestBody(request)));
        return;
    }
    if (request.method === "POST" && url.pathname === "/api/github/issues/create") {
        const body = await readRequestBody(request);
        sendJson(response, 201, await createIssue(body?.confirmationId));
        return;
    }
    if (request.method === "POST" && url.pathname === "/api/github/pulls/preview") {
        sendJson(response, 200, await preparePullRequest(await readRequestBody(request)));
        return;
    }
    if (request.method === "POST" && url.pathname === "/api/github/pulls/create") {
        const body = await readRequestBody(request);
        const result = await createPullRequest(body?.confirmationId);
        sendJson(response, 201, { number: result.number, url: result.html_url, title: result.title });
        return;
    }
    if (request.method === "POST" && url.pathname === "/api/github/sync") {
        sendJson(response, 200, await syncGitHub());
        return;
    }
    if (request.method === "GET" && url.pathname === "/api/trackers") {
        sendJson(response, 200, await getNumberTrackerData());
        return;
    }
    if (request.method === "POST" && url.pathname === "/api/trackers/refresh") {
        sendJson(response, 200, await refreshGitHubTrackers());
        return;
    }
    const trackerRoute = url.pathname.match(/^\/api\/trackers\/custom\/([^/]+)$/);
    if (request.method === "POST" && url.pathname === "/api/trackers/custom") {
        sendJson(response, 201, await addCustomTracker(await readRequestBody(request)));
        return;
    }
    if (trackerRoute && request.method === "PATCH") {
        sendJson(response, 200, await updateCustomTracker(
            decodeURIComponent(trackerRoute[1]),
            await readRequestBody(request),
        ));
        return;
    }
    if (trackerRoute && request.method === "DELETE") {
        sendJson(response, 200, await removeCustomTracker(decodeURIComponent(trackerRoute[1])));
        return;
    }
    const itemRoute = url.pathname.match(/^\/api\/items\/([^/]+)$/);
    if (request.method === "POST" && url.pathname === "/api/items") {
        sendJson(response, 201, await addItem(await readRequestBody(request)));
        return;
    }
    if (itemRoute && request.method === "PATCH") {
        const body = await readRequestBody(request);
        sendJson(response, 200, await updateStatus(decodeURIComponent(itemRoute[1]), body.status));
        return;
    }
    if (itemRoute && request.method === "DELETE") {
        sendJson(response, 200, await removeItem(decodeURIComponent(itemRoute[1])));
        return;
    }
    sendJson(response, 404, { error: "Not found." });
}

async function readRequestBody(request) {
    const chunks = [];
    let size = 0;
    for await (const chunk of request) {
        const buffer = Buffer.isBuffer(chunk) ? chunk : Buffer.from(chunk);
        size += buffer.length;
        if (size > 2_000_000) throw new Error("Request is too large.");
        chunks.push(buffer);
    }
    try {
        return JSON.parse(Buffer.concat(chunks).toString("utf8"));
    } catch {
        throw new Error("Request body must be valid JSON.");
    }
}

async function startServer() {
    const csrfToken = randomUUID();
    let origin = "";
    const server = createServer((request, response) => {
        handleRequest(request, response, { origin, csrfToken }).catch((error) => {
            const status = error.statusCode || (error.message === "Dashboard item not found." ? 404 : 400);
            sendJson(response, status, { error: error.message });
        });
    });
    await new Promise((resolve, reject) => {
        server.once("error", reject);
        server.listen(0, "127.0.0.1", resolve);
    });
    const address = server.address();
    if (!address || typeof address === "string") throw new Error("Dashboard server did not receive a valid address.");
    origin = `http://127.0.0.1:${address.port}`;
    return { server, url: `${origin}/` };
}

const actionHandlers = {
    add_item: requireGitHubLogin(async ({ input }) => addItem(input)),
    list_items: requireGitHubLogin(async () => listItems()),
    sync_github: requireGitHubLogin(async () => syncGitHub()),
    list_repositories: requireGitHubLogin(async () => loadRepositories()),
    list_repository_files: requireGitHubLogin(async ({ input }) =>
        getRepositoryFiles(input.repository, input.path ?? "", input.branch ?? "")),
    read_repository_file: requireGitHubLogin(async ({ input }) =>
        getRepositoryFile(input.repository, input.path, input.branch)),
    set_item_status: requireGitHubLogin(async ({ input }) => updateStatus(input.id, input.status)),
    remove_item: requireGitHubLogin(async ({ input }) => removeItem(input.id)),
};

function requireGitHubLogin(handler) {
    return async (context) => {
        await getGitHubIdentity();
        return handler(context);
    };
}

const [declaration] = manifest.canvases;

await joinSession({
    requestedEnvironmentVariables: ["GH_TOKEN"],
    canvases: {
        definitions: [
            createCanvas({
                ...declaration,
                actions: declaration.actions?.map((action) => {
                    const handler = actionHandlers[action.name];
                    if (typeof handler !== "function") {
                        throw new Error(`No handler for action "${action.name}" declared in extension.json`);
                    }
                    return { ...action, handler };
                }),
                open: async ({ instanceId }) => {
                    let entry = servers.get(instanceId);
                    if (!entry) {
                        entry = await startServer();
                        servers.set(instanceId, entry);
                    }
                    return { title: declaration.displayName, url: entry.url };
                },
                onClose: async ({ instanceId }) => {
                    const entry = servers.get(instanceId);
                    if (!entry) return;
                    servers.delete(instanceId);
                    await new Promise((resolve, reject) => {
                        entry.server.close((error) => error ? reject(error) : resolve());
                    });
                },
            }),
        ],
    },
});
