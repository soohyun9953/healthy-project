/**
 * geminiModels.js
 * Gemini API 모델 목록 및 공통 자동 폴백 호출 모듈
 *
 * - 1순위(FALLBACK_MODELS[0]): models/gemini-4-hydrogen (4세대 최신 주력, 무료/유료 지원, 3.8-flash 후속)
 * - 2순위: models/gemini-3.8-flash (3세대 최상위 고속/추론)
 * - 3순위: models/gemini-3.6-flash (3세대 균형 고속)
 * - 4순위: models/gemini-3.5-flash-lite (3세대 초경량·초고속)
 * - 5순위: models/gemini-2.5-flash-lite (레거시 경량 안전망, 종료일 미정)
 *
 * 종료/우회 모델(gemini-1.5-*, gemini-2.0-*, gemini-2.5-flash, gemini-2.5-pro, gemini-4-argon) 제외.
 * gemini-4-neon / gemini-4-carbon은 유료 티어 전용이므로 수동 선택 목록(SELECTABLE_GEMINI_MODELS)에만 제공.
 * (최종 업데이트: 2026-12-18)
 */

export const DEFAULT_GEMINI_MODEL = "gemini-4-hydrogen";

export const FALLBACK_MODELS = [
    "models/gemini-4-hydrogen",
    "models/gemini-3.8-flash",
    "models/gemini-3.6-flash",
    "models/gemini-3.5-flash-lite",
    "models/gemini-2.5-flash-lite",
];

export const SELECTABLE_GEMINI_MODELS = [
    { id: "gemini-4-hydrogen", label: "Gemini 4 Hydrogen (권장 · 4세대 최신 주력)" },
    { id: "gemini-4-neon", label: "Gemini 4 Neon (4세대 · 정밀 추론 · 유료 전용)" },
    { id: "gemini-4-carbon", label: "Gemini 4 Carbon (4세대 · 최상위 플래그십 · 유료 전용)" },
    { id: "gemini-3.8-flash", label: "Gemini 3.8 Flash (3세대 · 고성능 고속)" },
    { id: "gemini-3.6-flash", label: "Gemini 3.6 Flash (3세대 · 균형 고속)" },
    { id: "gemini-3.5-flash-lite", label: "Gemini 3.5 Flash-Lite (3세대 · 초경량 초고속)" },
    { id: "gemini-2.5-flash-lite", label: "Gemini 2.5 Flash-Lite (레거시 경량)" },
];

export const PREFERRED_MODEL_STORAGE_KEY = "gemini_preferred_model";

export function getPreferredGeminiModel() {
    if (typeof window === "undefined" || typeof localStorage === "undefined") {
        return DEFAULT_GEMINI_MODEL;
    }
    try {
        const saved = String(localStorage.getItem(PREFERRED_MODEL_STORAGE_KEY) || "").trim();
        if (!saved || saved === "auto") return DEFAULT_GEMINI_MODEL;
        return saved.replace(/^models\//, "");
    } catch {
        return DEFAULT_GEMINI_MODEL;
    }
}

export function setPreferredGeminiModel(modelId) {
    if (typeof window === "undefined" || typeof localStorage === "undefined") return;
    try {
        const raw = String(modelId || "auto").trim();
        if (!raw || raw === "auto") {
            localStorage.removeItem(PREFERRED_MODEL_STORAGE_KEY);
        } else {
            localStorage.setItem(PREFERRED_MODEL_STORAGE_KEY, raw.replace(/^models\//, ""));
        }
        window.dispatchEvent(new CustomEvent("gemini_model_changed"));
    } catch {
        // 스토리지 비활성 환경 무시
    }
}

export function normalizeGeminiModelId(modelId) {
    const raw = String(modelId || "").trim();
    const resolved = !raw || raw === "auto" ? getPreferredGeminiModel() : raw;
    return resolved.startsWith("models/") ? resolved : `models/${resolved}`;
}

/**
 * 지정 모델을 최우선으로 두고, 실패 시 FALLBACK_MODELS 순으로 중복 없이 이어 붙인 폴백 체인 반환.
 */
export function buildModelFallbackChain(preferredModel) {
    const first = normalizeGeminiModelId(preferredModel);
    const chain = [first];
    for (const m of FALLBACK_MODELS) {
        if (!chain.includes(m)) chain.push(m);
    }
    return chain;
}

function recordGeminiUsageSafe(modelId) {
    if (typeof window === "undefined" || typeof localStorage === "undefined") return;
    try {
        const usage = JSON.parse(localStorage.getItem("gemini_model_usage") || "{}");
        usage[modelId] = (usage[modelId] || 0) + 1;
        localStorage.setItem("gemini_model_usage", JSON.stringify(usage));
        window.dispatchEvent(new CustomEvent("gemini_usage_updated"));
    } catch {
        // 스토리지 비활성/손상 환경 무시
    }
}

async function fetchWithOptionalTimeout(url, options, timeoutMs) {
    if (!timeoutMs || timeoutMs <= 0) return fetch(url, options);
    const controller = new AbortController();
    const timer = setTimeout(() => controller.abort(), timeoutMs);
    try {
        return await fetch(url, { ...options, signal: controller.signal });
    } finally {
        clearTimeout(timer);
    }
}

let _proxyUnavailable = false;

/**
 * 단일 Gemini generateContent 요청 전송기.
 * 1차: 서버 프록시(/api/gemini-proxy)로 전송해 브라우저 네트워크 로그/URL에 키 노출 차단.
 * 2차: 프록시 미배포(404) 또는 네트워크 오류 시 x-goog-api-key 헤더 기반 직접 호출로 폴백.
 */
export async function postGeminiGenerateContent({ apiKey, modelId, body, timeoutMs = 0 }) {
    const normalizedModel = normalizeGeminiModelId(modelId);
    const { contents, generationConfig, systemInstruction, tools } = body || {};

    if (!_proxyUnavailable) {
        try {
            const proxyPayload = { apiKey, modelId: normalizedModel, contents, generationConfig };
            if (systemInstruction !== undefined) proxyPayload.systemInstruction = systemInstruction;
            if (tools !== undefined) proxyPayload.tools = tools;

            const proxyRes = await fetchWithOptionalTimeout(
                "/api/gemini-proxy",
                {
                    method: "POST",
                    headers: { "Content-Type": "application/json" },
                    body: JSON.stringify(proxyPayload),
                },
                timeoutMs
            );

            if (proxyRes.status !== 404) return proxyRes;
            _proxyUnavailable = true;
        } catch {
            // 프록시 미배포/네트워크 오류 시 직접 호출로 폴백
        }
    }

    const directUrl = `https://generativelanguage.googleapis.com/v1beta/${normalizedModel}:generateContent`;
    return fetchWithOptionalTimeout(
        directUrl,
        {
            method: "POST",
            headers: {
                "Content-Type": "application/json",
                "x-goog-api-key": apiKey,
            },
            body: JSON.stringify(body),
        },
        timeoutMs
    );
}

/**
 * 다중 API 키 순환 + 다중 모델 자동 폴백 + 서버 프록시 우선(/api/gemini-proxy) 공통 호출기.
 * - 한 모델이 404/400/429/5xx 또는 네트워크 오류로 실패하면 자동으로 다음 키/다음 모델로 전환한다.
 * - 어떤 경로에서도 API 키를 URL 쿼리스트링(?key=)에 싣지 않는다.
 */
export async function callGeminiWithFallback({
    apiKey,
    modelId,
    contents,
    generationConfig = { temperature: 0.1 },
    systemInstruction,
    tools,
    timeoutMs = 0,
}) {
    const keys = String(apiKey || "")
        .split(",")
        .map((k) => k.trim())
        .filter((k) => k.startsWith("AIza") || k.startsWith("AQ."));

    if (keys.length === 0) {
        const err = new Error("유효한 Gemini API 키가 없습니다. 설정창에서 API 키를 입력해 주세요.");
        err.status = 401;
        throw err;
    }

    const modelChain = buildModelFallbackChain(modelId);
    const requestBody = { contents, generationConfig };
    if (systemInstruction !== undefined) requestBody.systemInstruction = systemInstruction;
    if (tools !== undefined) requestBody.tools = tools;
    let lastError = null;

    for (const currentModel of modelChain) {
        for (const currentKey of keys) {
            let response = null;
            try {
                response = await postGeminiGenerateContent({
                    apiKey: currentKey,
                    modelId: currentModel,
                    body: requestBody,
                    timeoutMs,
                });
            } catch (netErr) {
                lastError = netErr;
                continue;
            }

            if (!response) continue;

            if (response.ok) {
                const data = await response.json();
                recordGeminiUsageSafe(currentModel);
                return { data, model: currentModel };
            }

            let errDetail = "";
            try {
                const errJson = await response.json();
                errDetail = errJson?.error?.message || "";
            } catch {
                // ignore non-json error body
            }

            const err = new Error(
                errDetail || `Gemini API 호출 실패 (${currentModel.split("/").pop()}, HTTP ${response.status})`
            );
            err.status = response.status;
            lastError = err;

            const isAuthOrQuotaError =
                response.status === 429 || response.status === 401 || response.status === 403;

            if (isAuthOrQuotaError) {
                // 현재 모델에서 다음 API 키 시도; 키를 모두 소진하면 외부 루프가 다음 모델로 전환
                continue;
            }

            // 404/400/5xx 등 모델 자체 오류 → 같은 모델에 다른 키를 재시도하지 않고 즉시 다음 모델로 전환
            console.warn(
                `[Gemini Fallback] ${currentModel} 실패 (HTTP ${response.status}) → 다음 모델로 자동 전환`
            );
            break;
        }
    }

    throw lastError || new Error("모든 Gemini 모델 호출에 실패했습니다.");
}
