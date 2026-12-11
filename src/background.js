const FASIH_ORIGIN = "https://fasih-sm.bps.go.id";
const FASIH_APP_URL = "https://fasih-sm.bps.go.id/app/";
const DNR_RULE_ID = 1001;

let rulesReadyPromise = null;

/**
 * Ensure declarativeNetRequest dynamic rule sets Origin and Referer for service worker
 * requests targeting fasih-sm.bps.go.id so Spring Security CSRF / WAF checks succeed.
 */
async function ensureFasihHeaderRules() {
  if (!chrome?.declarativeNetRequest?.updateDynamicRules) return;
  if (rulesReadyPromise) return rulesReadyPromise;

  rulesReadyPromise = (async () => {
    const rule = {
      id: DNR_RULE_ID,
      priority: 1,
      action: {
        type: "modifyHeaders",
        requestHeaders: [
          { header: "Origin", operation: "set", value: FASIH_ORIGIN },
          { header: "Referer", operation: "set", value: FASIH_APP_URL }
        ]
      },
      condition: {
        urlFilter: `${FASIH_ORIGIN}/*`,
        resourceTypes: ["xmlhttprequest"],
        initiatorDomains: [chrome.runtime.id]
      }
    };

    await chrome.declarativeNetRequest.updateDynamicRules({
      removeRuleIds: [DNR_RULE_ID],
      addRules: [rule]
    });
  })().catch((err) => {
    rulesReadyPromise = null;
    throw err;
  });

  return rulesReadyPromise;
}

if (chrome?.runtime?.onInstalled) {
  chrome.runtime.onInstalled.addListener(() => {
    rulesReadyPromise = null;
    ensureFasihHeaderRules().catch(() => {});
  });
}

if (chrome?.runtime?.onStartup) {
  chrome.runtime.onStartup.addListener(() => {
    rulesReadyPromise = null;
    ensureFasihHeaderRules().catch(() => {});
  });
}

async function readFasihCookies() {
  const cookies = await chrome.cookies.getAll({ url: FASIH_APP_URL });
  const byName = new Map();
  for (const c of cookies || []) {
    if (!byName.has(c.name)) {
      byName.set(c.name, c.value);
    }
  }
  const rawXsrf = byName.get("XSRF-TOKEN") || "";
  let xsrfToken = rawXsrf;
  try {
    xsrfToken = decodeURIComponent(rawXsrf);
  } catch {
    xsrfToken = rawXsrf;
  }

  return {
    hasCookies: byName.size > 0,
    hasSession: byName.has("SESSION") || byName.has("JSESSIONID"),
    xsrfToken
  };
}

function buildTargetUrl(path, params) {
  const target = new URL(String(path || ""), FASIH_ORIGIN);
  if (target.origin !== FASIH_ORIGIN) {
    throw new Error("URL target di luar fasih-sm.bps.go.id tidak diizinkan.");
  }
  if (params && typeof params === "object") {
    for (const [k, v] of Object.entries(params)) {
      if (v === undefined || v === null) continue;
      target.searchParams.set(k, typeof v === "string" ? v : String(v));
    }
  }
  return target.toString();
}

function parseRetryAfterMs(headerVal) {
  if (!headerVal) return null;
  const num = Number(headerVal);
  if (!Number.isNaN(num) && num > 0) return num * 1000;
  const dateMs = Date.parse(headerVal);
  if (!Number.isNaN(dateMs)) {
    const diff = dateMs - Date.now();
    return diff > 0 ? diff : null;
  }
  return null;
}

async function executeFasihFetch({ path, method = "GET", params = null, body = null }) {
  const targetUrl = buildTargetUrl(path, params);
  await ensureFasihHeaderRules();

  const cookieInfo = await readFasihCookies();
  const upperMethod = String(method || "GET").toUpperCase();
  const headers = {
    Accept: "application/json, text/plain, */*"
  };

  if (cookieInfo.xsrfToken) {
    headers["X-XSRF-TOKEN"] = cookieInfo.xsrfToken;
  }
  if (body !== null && body !== undefined && upperMethod !== "GET" && upperMethod !== "HEAD") {
    headers["Content-Type"] = "application/json";
  }

  let res;
  try {
    res = await fetch(targetUrl, {
      method: upperMethod,
      credentials: "include",
      headers,
      body: body !== null && body !== undefined && upperMethod !== "GET" && upperMethod !== "HEAD"
        ? JSON.stringify(body)
        : undefined,
      redirect: "manual"
    });
  } catch (err) {
    return {
      ok: false,
      status: 0,
      error: `Gagal menghubungi fasih-sm.bps.go.id: ${err?.message || "network error"}`
    };
  }

  if (res.type === "opaqueredirect" || (res.status >= 300 && res.status < 400)) {
    return {
      ok: false,
      status: 401,
      authRequired: true,
      error: "Sesi FASIH-SM belum login atau kedaluwarsa (redirect SSO). Silakan login ulang di fasih-sm.bps.go.id."
    };
  }

  const contentType = String(res.headers.get("content-type") || "").toLowerCase();

  if (res.status === 401 || res.status === 403) {
    const snippet = await res.text().catch(() => "");
    const wafBlocked = res.status === 403 && /waf|radware|request rejected|access denied|support id/i.test(snippet);
    return {
      ok: false,
      status: res.status,
      authRequired: res.status === 401 || (!wafBlocked && !cookieInfo.hasSession),
      wafBlocked,
      error: wafBlocked
        ? "Permintaan ditolak WAF FASIH-SM (HTTP 403). Buka tab fasih-sm.bps.go.id dan muat ulang sesi."
        : `Sesi FASIH-SM ditolak / kedaluwarsa (HTTP ${res.status}). Silakan login ulang di fasih-sm.bps.go.id.`
    };
  }

  if (!res.ok) {
    const snippet = await res.text().catch(() => "");
    return {
      ok: false,
      status: res.status,
      retryAfterMs: parseRetryAfterMs(res.headers.get("Retry-After")),
      error: `HTTP ${res.status} pada ${new URL(targetUrl).pathname}: ${snippet.slice(0, 180)}`
    };
  }

  const text = await res.text();
  if (contentType.includes("text/html") || /^\s*</.test(text)) {
    return {
      ok: false,
      status: 401,
      authRequired: true,
      error: "Respons FASIH-SM berupa HTML (sesi belum login SSO)."
    };
  }

  try {
    const data = text ? JSON.parse(text) : {};
    return { ok: true, status: res.status, data };
  } catch {
    return {
      ok: false,
      status: res.status,
      error: `Respons JSON tidak valid dari ${new URL(targetUrl).pathname}`
    };
  }
}

async function checkFasihSession() {
  const cookieInfo = await readFasihCookies();
  if (!cookieInfo.hasCookies) {
    return {
      active: false,
      hasCookies: false,
      error: "Belum ada cookie login fasih-sm.bps.go.id di browser."
    };
  }

  const checkRes = await executeFasihFetch({
    path: "/app/api/survey/api/v1/users/check-user",
    method: "POST",
    body: {}
  });

  if (!checkRes.ok) {
    return {
      active: false,
      hasCookies: true,
      authRequired: Boolean(checkRes.authRequired),
      wafBlocked: Boolean(checkRes.wafBlocked),
      error: checkRes.error
    };
  }

  const userData = checkRes.data?.data || checkRes.data || {};
  let myInfo = null;
  const infoRes = await executeFasihFetch({
    path: "/app/api/survey/api/v1/users/myinfo",
    method: "GET"
  });
  if (infoRes.ok) {
    myInfo = infoRes.data?.data || infoRes.data || null;
  }

  return {
    active: true,
    hasXsrf: Boolean(cookieInfo.xsrfToken),
    user: {
      id: userData.id || myInfo?.id || "",
      fullname: userData.fullname || myInfo?.fullname || "",
      username: userData.username || myInfo?.username || "",
      email: userData.email || userData.username || myInfo?.username || "",
      regionId: myInfo?.regionId || []
    }
  };
}

chrome.runtime.onMessage.addListener((msg, _sender, sendResponse) => {
  if (!msg || typeof msg.type !== "string") return false;

  if (msg.type === "FASIH_CHECK_SESSION") {
    checkFasihSession()
      .then((res) => sendResponse(res))
      .catch((err) => sendResponse({ active: false, error: err?.message || "Gagal memeriksa sesi FASIH-SM." }));
    return true;
  }

  if (msg.type === "FASIH_FETCH") {
    executeFasihFetch(msg)
      .then((res) => sendResponse(res))
      .catch((err) => sendResponse({ ok: false, status: 0, error: err?.message || "Gagal fetch FASIH-SM." }));
    return true;
  }

  if (msg.type === "FASIH_OPEN_LOGIN") {
    chrome.tabs
      .create({ url: FASIH_APP_URL })
      .then(() => sendResponse({ ok: true }))
      .catch((err) => sendResponse({ ok: false, error: err?.message || "Gagal membuka tab FASIH-SM." }));
    return true;
  }

  return false;
});
