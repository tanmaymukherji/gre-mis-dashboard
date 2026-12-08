import { createClient } from "npm:@supabase/supabase-js@2";
import * as XLSX from "npm:xlsx@0.18.5";

const corsHeaders = {
  "Access-Control-Allow-Origin": "*",
  "Access-Control-Allow-Headers": "authorization, x-client-info, apikey, content-type, x-gre-admin-session, x-gre-user-session",
  "Access-Control-Allow-Methods": "POST, OPTIONS",
};

const supabaseUrl = Deno.env.get("SUPABASE_URL") ?? "";
const serviceRoleKey =
  Deno.env.get("GRE_MIS_SERVICE_ROLE_KEY") ??
  Deno.env.get("SUPABASE_SERVICE_ROLE_KEY") ??
  Deno.env.get("SELCO_VENDOR_SERVICE_ROLE_KEY") ??
  "";
const gmailClientId = Deno.env.get("GMAIL_CLIENT_ID") ?? "";
const gmailClientSecret = Deno.env.get("GMAIL_CLIENT_SECRET") ?? "";
const gmailRefreshToken = Deno.env.get("GMAIL_REFRESH_TOKEN") ?? "";
const gmailSenderEmail = Deno.env.get("GMAIL_SENDER_EMAIL") ?? "help@greenruraleconomy.in";
const helpGmailClientId = Deno.env.get("HELP_GMAIL_CLIENT_ID") ?? gmailClientId;
const helpGmailClientSecret = Deno.env.get("HELP_GMAIL_CLIENT_SECRET") ?? gmailClientSecret;
const helpGmailRefreshToken = Deno.env.get("HELP_GMAIL_REFRESH_TOKEN") ?? gmailRefreshToken;
const helpGmailSenderEmail = Deno.env.get("HELP_GMAIL_SENDER_EMAIL") ?? "help@greenruraleconomy.in";
const solutionGmailClientId = Deno.env.get("SOLUTION_GMAIL_CLIENT_ID") ?? gmailClientId;
const solutionGmailClientSecret = Deno.env.get("SOLUTION_GMAIL_CLIENT_SECRET") ?? gmailClientSecret;
const solutionGmailRefreshToken = Deno.env.get("SOLUTION_GMAIL_REFRESH_TOKEN") ?? "";
const solutionGmailSenderEmail = Deno.env.get("SOLUTION_GMAIL_SENDER_EMAIL") ?? "solution@greenruraleconomy.in";
const openRouterApiKey = Deno.env.get("OPENROUTER_API_KEY") ?? Deno.env.get("GRE_MIS_OPENROUTER_API_KEY") ?? "";
const geminiApiKey = Deno.env.get("GEMINI_API_KEY") ?? Deno.env.get("GRE_MIS_GEMINI_API_KEY") ?? "";
const deepSeekApiKey = Deno.env.get("DEEPSEEK_API_KEY") ?? Deno.env.get("GRE_MIS_DEEPSEEK_API_KEY") ?? "";
const openAiApiKey = Deno.env.get("OPENAI_API_KEY") ?? Deno.env.get("GRE_MIS_OPENAI_API_KEY") ?? "";
const defaultAiProvider = (Deno.env.get("GRE_MIS_AI_PROVIDER") ?? "openrouter").toLowerCase();
const defaultOpenRouterModel = Deno.env.get("GRE_MIS_OPENROUTER_MODEL") ?? "openai/gpt-4.1-mini";
const defaultGeminiModel = Deno.env.get("GRE_MIS_GEMINI_MODEL") ?? "gemini-2.0-flash";
const defaultDeepSeekModel = Deno.env.get("GRE_MIS_DEEPSEEK_MODEL") ?? "deepseek-chat";
const defaultOpenAiModel = Deno.env.get("GRE_MIS_OPENAI_MODEL") ?? "gpt-4.1-mini";
const aiPromptVersion = "2026-05-01.gre-mis.v1";
const aiSchemaVersion = "gre-mis-need-intelligence.v1";
const mapplsAccessToken = Deno.env.get("MAPPLS_ACCESS_TOKEN") ?? Deno.env.get("GRE_MIS_MAPPLS_ACCESS_TOKEN") ?? "";
const greLoginBaseUrl = Deno.env.get("GRE_LOGIN_BASE_URL") ?? "https://login.platformcommons.org/gateway";
const greCtldBaseUrl = Deno.env.get("GRE_CTLD_BASE_URL") ?? "https://login.platformcommons.org/ctld";
const grePtldBaseUrl = Deno.env.get("GRE_PTLD_BASE_URL") ?? "https://login.platformcommons.org/ptld";
const greSiteOrigin = Deno.env.get("GRE_SITE_ORIGIN") ?? "https://greenruraleconomy.in";
const greMasterLogin = Deno.env.get("GRE_MASTER_LOGIN") ?? "";
const greMasterTenant = Deno.env.get("GRE_MASTER_TENANT") ?? "green_rural_economy";
const greMasterPassword = Deno.env.get("GRE_MASTER_PASSWORD") ?? "";
const greGovernorLogin = Deno.env.get("GRE_GOVERNOR_LOGIN") ?? greMasterLogin;
const greGovernorTenant = Deno.env.get("GRE_GOVERNOR_TENANT") ?? greMasterTenant;
const greGovernorPassword = Deno.env.get("GRE_GOVERNOR_PASSWORD") ?? greMasterPassword;
const greGovernorTraderId = Deno.env.get("GRE_GOVERNOR_TRADER_ID") ?? "37";
const greTraderCredentialsJson = Deno.env.get("GRE_TRADER_CREDENTIALS_JSON") ?? "{}";
const greTraderCredentialsBase64 = Deno.env.get("GRE_TRADER_CREDENTIALS_BASE64") ?? "";
const greTemporaryUserPassword = Deno.env.get("GRE_TEMP_USER_PASSWORD") ?? "gre@1234";
const greMarketId = Deno.env.get("GRE_MARKET_ID") ?? "5";
const greChannelId = Deno.env.get("GRE_CHANNEL_ID") ?? "4";
const greInboundReportName = Deno.env.get("GRE_INBOUND_REPORT_NAME") ?? "MARKIFY_GRE.REQUEST_DETAILS_REPORT";
const greTraderReportName = Deno.env.get("GRE_TRADER_REPORT_NAME") ?? "MARKIFY_REPORT.MARKET_TRADER_BASIC_DETAILS";
const greSolutionReportName =
  Deno.env.get("GRE_SOLUTION_REPORT_NAME") ?? "MARKIFY_REPORT.GRE_SOLUTION_WITH_OFFERINGS_DETAILS";
const githubAssetToken =
  Deno.env.get("GRE_MIS_GITHUB_TOKEN") ??
  Deno.env.get("GITHUB_TOKEN") ??
  Deno.env.get("GITHUB_ACTIONS_TOKEN") ??
  Deno.env.get("GRE_GITHUB_TOKEN") ??
  "";
const githubAssetRepo = Deno.env.get("GRE_MIS_GITHUB_ASSET_REPO") ?? "tanmaymukherji/gre-chatbot";
const githubAssetBranch = Deno.env.get("GRE_MIS_GITHUB_ASSET_BRANCH") ?? "main";
const githubAssetRoot = Deno.env.get("GRE_MIS_GITHUB_ASSET_ROOT") ?? "public/uploads/local-offerings";
const askGreBaseUrl = Deno.env.get("ASKGRE_BASE_URL") ?? "https://askgre.grameee.org";
const greMisBaseUrl = Deno.env.get("GRE_MIS_BASE_URL") ?? "https://gre.grameee.org";
const libreTranslateApiUrl = Deno.env.get("LIBRETRANSLATE_API_URL") ?? "https://libretranslate.com/translate";
const libreTranslateApiKey = Deno.env.get("LIBRETRANSLATE_API_KEY") ?? "";

const adminClient = createClient(supabaseUrl, serviceRoleKey, {
  auth: { persistSession: false },
});

function jsonResponse(body: unknown, status = 200) {
  return new Response(JSON.stringify(body), {
    status,
    headers: {
      ...corsHeaders,
      "Content-Type": "application/json",
    },
  });
}

function requireString(value: unknown) {
  return typeof value === "string" ? value.trim() : "";
}

type GreLoginCredentials = {
  userLogin: string;
  tenantLogin: string;
  password: string;
};

class GreTraderPasswordRequiredError extends Error {
  code = "GRE_TRADER_PASSWORD_REQUIRED";
  traderId: string;
  tenantLogin: string;

  constructor(traderId: string, tenantLogin: string) {
    super(`The GRE password was rejected for trader ${traderId}. Enter the alternate GRE admin password to continue.`);
    this.name = "GreTraderPasswordRequiredError";
    this.traderId = traderId;
    this.tenantLogin = tenantLogin;
  }
}

class GreAuthenticationRejectedError extends Error {
  constructor(message: string) {
    super(message);
    this.name = "GreAuthenticationRejectedError";
  }
}

function getGreTraderCredentials(
  traderId: string,
  tenantLoginFallback: string,
  passwordOverride = "",
): GreLoginCredentials {
  let registry: Record<string, unknown> = {};
  try {
    const registryJson = greTraderCredentialsBase64
      ? atob(greTraderCredentialsBase64)
      : greTraderCredentialsJson;
    const parsed = JSON.parse(registryJson);
    if (parsed && typeof parsed === "object" && !Array.isArray(parsed)) {
      registry = parsed as Record<string, unknown>;
    }
  } catch {
    throw new Error("GRE trader credential registry is not valid JSON.");
  }
  const entry = registry[traderId];
  if (traderId === greGovernorTraderId) {
    const record = entry && typeof entry === "object" && !Array.isArray(entry)
      ? entry as Record<string, unknown>
      : {};
    const credentials = {
      userLogin: requireString(record.userLogin) || greGovernorLogin,
      tenantLogin: requireString(record.tenantLogin) || greGovernorTenant || tenantLoginFallback,
      password: requireString(passwordOverride) || requireString(record.password) || greGovernorPassword || greTemporaryUserPassword,
    };
    if (!credentials.userLogin || !credentials.tenantLogin || !credentials.password) {
      throw new Error(`GRE governor credentials are incomplete for trader ${traderId}.`);
    }
    return credentials;
  }
  const record = entry && typeof entry === "object" && !Array.isArray(entry)
    ? entry as Record<string, unknown>
    : {};
  const credentials = {
    userLogin: requireString(record.userLogin) || greGovernorLogin,
    tenantLogin: requireString(record.tenantLogin) || tenantLoginFallback,
    password: requireString(passwordOverride) || requireString(record.password) || greTemporaryUserPassword,
  };
  if (!credentials.userLogin || !credentials.tenantLogin || !credentials.password) {
    throw new Error(`GRE credentials are incomplete for trader ${traderId}.`);
  }
  return credentials;
}

function normalizeEmailList(value: unknown): string[] {
  const list = Array.isArray(value) ? value : String(value || "").split(/[;,]/);
  return list
    .map((item: unknown) => String(item ?? "").trim().toLowerCase())
    .filter((item: string) => /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(item));
}

function formatLgdGeographyLabel(row: Record<string, unknown>) {
  const country = "India";
  const block = requireString(row.block_name || row.gram_panchayat_name || row.village_name);
  const city = requireString(row.district_name);
  const state = requireString(row.state_name);
  const kind = requireString(row.location_kind).toLowerCase();
  if (block && city && state) return [block, city, state, country].filter(Boolean).join(", ");
  if (city && state) return [city, state, country].filter(Boolean).join(", ");
  if (state) return [state, country].filter(Boolean).join(", ");
  if (kind === "country") return country;
  return requireString(row.display_label) || country;
}

function buildLgdGeographyVariants(row: Record<string, unknown>) {
  const country = "India";
  const block = requireString(row.block_name || row.gram_panchayat_name || row.village_name);
  const city = requireString(row.district_name);
  const state = requireString(row.state_name);
  const display = requireString(row.display_label);
  const variants = new Set<string>();
  if (block && city && state) variants.add([block, city, state, country].filter(Boolean).join(", "));
  if (city && state) variants.add([city, state, country].filter(Boolean).join(", "));
  if (state) variants.add([state, country].filter(Boolean).join(", "));
  variants.add(country);
  if (display) variants.add(display);
  return [...variants].filter(Boolean);
}

function scoreLgdSuggestion(label: string, query: string) {
  const normalizedLabel = requireString(label).toLowerCase();
  const normalizedQuery = requireString(query).toLowerCase();
  if (!normalizedLabel || !normalizedQuery) return -1;
  if (normalizedLabel === normalizedQuery) return 400;
  if (normalizedLabel.startsWith(`${normalizedQuery},`)) return 320;
  if (normalizedLabel.startsWith(normalizedQuery)) return 280;
  const parts = normalizedLabel.split(",").map((item) => item.trim());
  if (parts[0] === normalizedQuery) return 260;
  if (parts.some((part) => part === normalizedQuery)) return 220;
  if (parts.some((part) => part.startsWith(normalizedQuery))) return 180;
  if (normalizedLabel.includes(normalizedQuery)) return 120;
  return 0;
}

function buildRankedLgdSuggestions(rows: Record<string, unknown>[], query: string) {
  const seen = new Set<string>();
  return rows
    .flatMap((row) => buildLgdGeographyVariants(row))
    .filter((label) => {
      const key = requireString(label).toLowerCase();
      if (!key || seen.has(key)) return false;
      seen.add(key);
      return true;
    })
    .map((label) => ({ label, score: scoreLgdSuggestion(label, query) }))
    .filter((item) => item.score > 0)
    .sort((left, right) => right.score - left.score || left.label.localeCompare(right.label))
    .slice(0, 20)
    .map((item) => item.label);
}

function decodeJwtPayload(token: string) {
  const normalized = requireString(token);
  if (!normalized) return null;
  const parts = normalized.split(".");
  if (parts.length < 2) return null;
  try {
    const base64 = parts[1].replace(/-/g, "+").replace(/_/g, "/");
    const padded = base64.padEnd(Math.ceil(base64.length / 4) * 4, "=");
    const decoded = atob(padded);
    return JSON.parse(decoded) as Record<string, unknown>;
  } catch {
    return null;
  }
}

async function resolveGrameeeAuthUser(grameeeAccessToken: string) {
  const normalizedToken = requireString(grameeeAccessToken);
  if (!normalizedToken) return null;

  const { data: authData, error: authError } = await adminClient.auth.getUser(normalizedToken);
  if (!authError && authData?.user) {
    return authData.user;
  }

  const jwtPayload = decodeJwtPayload(normalizedToken);
  if (!jwtPayload) return null;

  const appMetadata = (jwtPayload.app_metadata || {}) as Record<string, unknown>;
  const userMetadata = (jwtPayload.user_metadata || jwtPayload.raw_user_meta_data || {}) as Record<string, unknown>;

  return {
    email: requireString(jwtPayload.email),
    app_metadata: appMetadata,
    user_metadata: userMetadata,
    raw_user_meta_data: userMetadata,
  } as unknown as { email?: string | null; app_metadata?: Record<string, unknown>; user_metadata?: Record<string, unknown>; raw_user_meta_data?: Record<string, unknown> };
}

function resolveGrameeeSummaryFallback(summary: unknown) {
  const record = summary && typeof summary === "object" ? summary as Record<string, unknown> : null;
  if (!record) return null;
  const email = requireString(record.email).toLowerCase();
  if (!email) return null;
  return {
    email,
    user_metadata: {
      full_name: requireString(record.fullName || record.full_name),
      first_name: requireString(record.firstName || record.first_name),
      username: requireString(record.username),
      phone: requireString(record.phone),
    },
    raw_user_meta_data: {
      full_name: requireString(record.fullName || record.full_name),
      first_name: requireString(record.firstName || record.first_name),
      username: requireString(record.username),
      phone: requireString(record.phone),
    },
    app_metadata: {},
  } as unknown as { email?: string | null; app_metadata?: Record<string, unknown>; user_metadata?: Record<string, unknown>; raw_user_meta_data?: Record<string, unknown> };
}

function escapeHtml(value: unknown) {
  return requireString(value)
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;")
    .replaceAll("'", "&#39;");
}

function asStringArray(value: unknown) {
  if (Array.isArray(value)) return value.map((item) => requireString(item)).filter(Boolean);
  if (typeof value === "string") {
    return value.split(/[;,|]/).map((item) => item.trim()).filter(Boolean);
  }
  return [];
}

function normalizeLanguageLabel(value: unknown) {
  const text = requireString(value);
  if (!text) return "";
  const normalized = text.toLowerCase();
  if (["eng", "english"].includes(normalized)) return "ENGLISH";
  if (["hin", "hindi"].includes(normalized)) return "HINDI";
  if (["odia", "oriya", "odiya", "od"].includes(normalized)) return "ODIA";
  return text.toUpperCase();
}

function normalizeLanguageArray(value: unknown) {
  return uniqueStrings(asStringArray(value).map((item) => normalizeLanguageLabel(item)).filter(Boolean));
}

function parseBoolean(value: unknown) {
  if (typeof value === "boolean") return value;
  const normalized = requireString(value).toLowerCase();
  if (!normalized || normalized === "null") return null;
  if (["yes", "true", "1"].includes(normalized)) return true;
  if (["no", "false", "0"].includes(normalized)) return false;
  return null;
}

function parseNumber(value: unknown, fallback = 0) {
  if (typeof value === "number" && Number.isFinite(value)) return value;
  const normalized = requireString(value).replace(/[^0-9.-]/g, "");
  if (!normalized) return fallback;
  const parsed = Number(normalized);
  return Number.isFinite(parsed) ? parsed : fallback;
}

function normalizeCell(value: unknown) {
  if (value === null || value === undefined) return null;
  const text = String(value).trim();
  return text.length ? text : null;
}

function rowValue(row: Record<string, unknown>, aliases: string[]) {
  for (const alias of aliases) {
    if (Object.prototype.hasOwnProperty.call(row, alias)) {
      const value = requireString(row[alias]);
      if (value) return value;
    }
  }
  const normalizedAliases = aliases.map((alias) => alias.toLowerCase().replace(/[^a-z0-9]+/g, ""));
  for (const [key, value] of Object.entries(row)) {
    const normalizedKey = key.toLowerCase().replace(/[^a-z0-9]+/g, "");
    if (normalizedAliases.includes(normalizedKey)) {
      const text = requireString(value);
      if (text) return text;
    }
  }
  return "";
}

function rowDateValue(row: Record<string, unknown>, aliases: string[]) {
  for (const alias of aliases) {
    if (Object.prototype.hasOwnProperty.call(row, alias)) {
      const parsed = parseWorkbookDate(row[alias])?.slice(0, 10) || requireString(row[alias]);
      if (parsed) return parsed;
    }
  }
  const normalizedAliases = aliases.map((alias) => alias.toLowerCase().replace(/[^a-z0-9]+/g, ""));
  for (const [key, value] of Object.entries(row)) {
    const normalizedKey = key.toLowerCase().replace(/[^a-z0-9]+/g, "");
    if (normalizedAliases.includes(normalizedKey)) {
      const parsed = parseWorkbookDate(value)?.slice(0, 10) || requireString(value);
      if (parsed) return parsed;
    }
  }
  return "";
}

function stripHtml(html: string | null) {
  if (!html) return "";
  return html
    .replace(/<style[\s\S]*?<\/style>/gi, " ")
    .replace(/<script[\s\S]*?<\/script>/gi, " ")
    .replace(/<[^>]+>/g, " ")
    .replace(/&nbsp;/g, " ")
    .replace(/&amp;/g, "&")
    .replace(/\s+/g, " ")
    .trim();
}

function uniqueStrings(values: string[]) {
  return [...new Set(values.filter(Boolean))];
}

function getStoredPayloadRecord(value: unknown) {
  if (!value || typeof value !== "object") return {} as Record<string, unknown>;
  const record = value as Record<string, unknown>;
  if (record.payload && typeof record.payload === "object") {
    return record.payload as Record<string, unknown>;
  }
  return record;
}

async function invalidateAskGreSearchCache() {
  const target = `${askGreBaseUrl.replace(/\/+$/, "")}/api/admin/cache`;
  try {
    const response = await fetch(target, {
      method: "POST",
      headers: {
        "content-type": "application/json",
        "cache-control": "no-store",
      },
      body: JSON.stringify({ source: "gre-mis-admin" }),
    });
    if (!response.ok) {
      const text = await response.text();
      console.warn("AskGRE cache invalidation failed:", response.status, text);
    }
  } catch (error) {
    console.warn("AskGRE cache invalidation request failed:", error instanceof Error ? error.message : String(error));
  }
}

function tokenizeLooseText(value: unknown, minimumLength = 4) {
  return uniqueStrings(
    requireString(value)
      .toLowerCase()
      .split(/[^a-z0-9]+/)
      .map((entry) => entry.trim())
      .filter((entry) => entry.length >= minimumLength),
  );
}

function normalizeNeedTag(tag: unknown) {
  return requireString(tag)
    .toLowerCase()
    .replace(/[_/]+/g, " ")
    .replace(/\bstreet\s+lights?\b/g, "street lighting")
    .replace(/\bdecentralised\b/g, "decentralized")
    .replace(/\blow[\s-]+cost\b/g, "low cost")
    .replace(/\bvillage[\s-]+level\b/g, "village level")
    .replace(/\blast[\s-]+mile\b/g, "last mile")
    .replace(/\s+/g, " ")
    .trim();
}

function isWeakNeedTag(tag: unknown) {
  const normalized = normalizeNeedTag(tag);
  if (!normalized || normalized.length < 3) return true;
  if (needTagStopwords.has(normalized)) return true;
  const parts = normalized.split(" ").filter(Boolean);
  if (!parts.length) return true;
  if (parts.every((part) => needTagStopwords.has(part) || /^\d+$/.test(part))) return true;
  if (parts.length === 1 && parts[0].length < 5 && !["solar", "rural", "laser"].includes(parts[0])) return true;
  return false;
}

function extractNeedPriorityPhrases(value: unknown) {
  const text = requireString(value).toLowerCase();
  return uniqueStrings(
    needPriorityPhraseSignals
      .filter((signal) => signal.patterns.some((pattern) => text.includes(pattern)))
      .map((signal) => signal.label),
  );
}

function extractNeedWindowPhrases(value: unknown) {
  const text = requireString(value)
    .toLowerCase()
    .replace(/[\r\n]+/g, " ")
    .replace(/\s+/g, " ");
  const phrases: string[] = [];
  const windowPatterns = [
    /seeking\s+([^.;:]+)/g,
    /looking for\s+([^.;:]+)/g,
    /solutions should be\s+([^.;:]+)/g,
    /we need\s+([^.;:]+)/g,
    /required to be\s+([^.;:]+)/g,
  ];
  for (const pattern of windowPatterns) {
    for (const match of text.matchAll(pattern)) {
      const fragment = requireString(match[1]);
      if (!fragment) continue;
      for (const piece of fragment.split(/,| and /g)) {
        const normalized = normalizeNeedTag(piece);
        if (!isWeakNeedTag(normalized) && normalized.split(" ").length <= 4) phrases.push(normalized);
      }
    }
  }
  return uniqueStrings(phrases);
}

const genericThematicTerms = new Set([
  "business",
  "business consultation",
  "business mentoring",
  "business development",
  "training",
  "capacity building",
  "advisory",
  "consulting",
  "consultancy",
  "technology",
  "infrastructure",
  "vendor",
  "connect collaborate",
  "entrepreneurship",
  "business training",
  "finance",
  "funding",
  "investments",
]);

const domainStopwords = new Set([
  "project",
  "projects",
  "village",
  "villages",
  "support",
  "farmers",
  "farmer",
  "guidance",
  "implement",
  "implementation",
  "funding",
  "need",
  "needs",
  "management",
  "going",
  "under",
  "null",
  "shared",
  "solutions",
  "solution",
  "business",
  "consultation",
  "mentoring",
]);

const needTagStopwords = new Set([
  "a",
  "an",
  "and",
  "are",
  "as",
  "at",
  "be",
  "been",
  "being",
  "by",
  "can",
  "could",
  "demands",
  "different",
  "for",
  "from",
  "functional",
  "government",
  "have",
  "in",
  "into",
  "is",
  "it",
  "its",
  "need",
  "needs",
  "of",
  "offerings",
  "our",
  "over",
  "raised",
  "scheme",
  "schemes",
  "service",
  "services",
  "should",
  "solution",
  "solutions",
  "support",
  "that",
  "the",
  "their",
  "there",
  "these",
  "this",
  "to",
  "transfer",
  "under",
  "we",
  "while",
  "with",
]);

const needPriorityPhraseSignals = [
  { label: "street lighting", patterns: ["street lighting", "street lights", "street light", "streetlight", "streetlights"] },
  { label: "rural street lighting", patterns: ["rural street lighting", "rural street lights", "rural street light"] },
  { label: "solar street lighting", patterns: ["solar street lighting", "solar street lights", "solar street light"] },
  { label: "community lighting", patterns: ["community lighting", "lighting solutions for the community"] },
  { label: "decentralized", patterns: ["decentralized", "decentralised"] },
  { label: "low cost", patterns: ["low cost", "low-cost", "cost effective", "cost-effective"] },
  { label: "affordable", patterns: ["affordable"] },
  { label: "maintainable", patterns: ["maintainable", "easy to maintain", "easy maintenance"] },
  { label: "village level", patterns: ["village level", "village-level"] },
  { label: "scalable", patterns: ["scalable", "scale across", "scale-up"] },
  { label: "small habitations", patterns: ["small habitations", "small settlements", "small villages"] },
  { label: "remote settlements", patterns: ["remote settlements", "remote settlement", "remote habitations", "remote villages"] },
  { label: "last mile delivery", patterns: ["last-mile delivery", "last mile delivery"] },
  { label: "public lighting", patterns: ["public lighting", "community street lighting"] },
  { label: "off-grid lighting", patterns: ["off-grid lighting", "off grid lighting"] },
  { label: "community infrastructure", patterns: ["community infrastructure", "shared infrastructure"] },
];

const ruleThemeSignals = [
  { label: "dairy", patterns: ["dairy", "milk", "milching", "cow", "cows", "livestock", "fodder"] },
  { label: "solar", patterns: ["solar", "street light", "street lights", "streetlight"] },
  { label: "wild mango", patterns: ["wild mango", "mango", "amchur", "ntfp", "forest produce"] },
  { label: "goatery", patterns: ["goat", "goatery", "goat farming"] },
  { label: "poultry", patterns: ["poultry", "chicken", "broiler", "layer"] },
  { label: "fisheries", patterns: ["fishery", "fisheries", "aquaculture", "fish farming"] },
  { label: "makhana", patterns: ["makhana", "fox nut"] },
  { label: "soap", patterns: ["soap", "soaps", "detergent"] },
  { label: "branding", patterns: ["branding", "logo", "packaging", "marketplace onboarding"] },
  { label: "business planning", patterns: ["business plan", "business development plan", "costing", "pricing"] },
];

const ruleNeedKindPatterns = [
  { label: "finance", patterns: ["finance", "funding", "credit", "loan", "financial support"] },
  { label: "product", patterns: ["machine", "machinery", "equipment", "plant", "street light", "product", "unit"] },
  { label: "knowledge", patterns: ["manual", "video", "sop", "blog", "knowledge product", "guide"] },
  { label: "service", patterns: ["training", "consulting", "consultancy", "mentoring", "technology transfer", "advisory"] },
];

const ruleServiceKindPatterns = [
  { label: "training", patterns: ["training", "capacity building"] },
  { label: "consulting", patterns: ["consulting", "consultancy", "business consultation"] },
  { label: "mentoring", patterns: ["mentoring", "business mentoring"] },
  { label: "technology transfer", patterns: ["technology transfer"] },
  { label: "advisory", patterns: ["advisory"] },
];

function splitLooseList(value: string | null, separators = [",", ";", "\n"]) {
  if (!value) return [];
  let working = value;
  separators.forEach((separator) => {
    working = working.split(separator).join("|");
  });
  return uniqueStrings(
    working
      .split("|")
      .map((entry) => entry.trim())
      .filter(Boolean),
  );
}

function splitGeographies(value: string | null) {
  if (!value) return [];
  if (value.includes(";") || value.includes("\n") || value.includes("|")) {
    return splitLooseList(value, [";", "\n", "|"]);
  }
  return [value.trim()].filter(Boolean);
}

function buildSearchDocument(parts: Array<string | null | string[]>) {
  return parts
    .flatMap((part) => Array.isArray(part) ? part : [part])
    .filter(Boolean)
    .join(" | ")
    .replace(/\s+/g, " ")
    .trim();
}

function chunkArray<T>(items: T[], size = 250) {
  const out: T[][] = [];
  for (let index = 0; index < items.length; index += size) {
    out.push(items.slice(index, index + size));
  }
  return out;
}

function parseWorkbookDate(value: unknown) {
  const text = requireString(value);
  if (!text) return null;
  const parts = text.match(/^(\d{1,2})-(\d{1,2})-(\d{4})(?:\s+(\d{1,2}):(\d{2})(?::(\d{2}))?)?$/);
  if (parts) {
    const [, day, month, year, hour = "0", minute = "0", second = "0"] = parts;
    return new Date(Date.UTC(Number(year), Number(month) - 1, Number(day), Number(hour), Number(minute), Number(second))).toISOString();
  }
  const parsed = new Date(text);
  return Number.isNaN(parsed.getTime()) ? null : parsed.toISOString();
}

function readWorkbookRows(buffer: ArrayBuffer) {
  const workbook = XLSX.read(buffer, { type: "array" });
  const firstSheet = workbook.SheetNames[0];
  return XLSX.utils.sheet_to_json<Record<string, unknown>>(workbook.Sheets[firstSheet], {
    defval: "",
    raw: false,
  });
}

function bytesToBase64(bytes: Uint8Array) {
  let binary = "";
  const chunkSize = 0x8000;
  for (let index = 0; index < bytes.length; index += chunkSize) {
    binary += String.fromCharCode(...bytes.slice(index, index + chunkSize));
  }
  return btoa(binary);
}

async function createWorkbookDownloadPayload(buffer: ArrayBuffer, fileName: string, mimeType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet") {
  return {
    fileName,
    mimeType,
    base64: bytesToBase64(new Uint8Array(buffer)),
  };
}

function escapeExcelHtml(value: unknown) {
  return requireString(value)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/\n/g, "<br>");
}

function escapeExcelXml(value: unknown) {
  const str = value === null || value === undefined ? "" : String(value);
  return str
    .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, " ")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function buildSeekerSolutionEntries(notes: unknown) {
  const text = requireString(notes).replace(/\r/g, "\n");
  if (!text) return "";
  const section = text.match(/solutions\s+shared\s*:\s*([\s\S]*?)(?:\n\s*solution\s+links\s+shared\s+with\s+seeker|$)/i)?.[1] || "";
  const entries = section.split(/,|;|\n/).map((s) => s.trim()).filter(Boolean);
  return entries.map((entry) => {
    const parts = entry.split(/\s*:\s*/);
    if (parts.length >= 3) {
      const name = parts[0];
      const provider = parts[1];
      const url = parts.slice(2).join(": ");
      return `${escapeExcelXml(name)} | ${escapeExcelXml(provider)}\n${escapeExcelXml(url)}`;
    }
    if (parts.length === 2) {
      return `${escapeExcelXml(parts[0])}\n${escapeExcelXml(parts[1])}`;
    }
    return escapeExcelXml(entry);
  }).join("\n\n");
}

function getSharedSolutionSection(notes: unknown) {
  const text = requireString(notes).replace(/\r/g, "\n");
  if (!text) return "";
  return text.match(/solutions\s+shared\s*:?\s*([\s\S]*?)(?:\n\s*solution\s+links\s+shared\s+with\s+seeker|\n\s*seeker\s+comments|$)/i)?.[1] || "";
}

function countSharedSolutionsFromNotes(notes: unknown) {
  const section = getSharedSolutionSection(notes);
  if (!section) return 0;
  const numberedEntries = section.match(/(?:^|\n)\s*\d+\.\s+[\s\S]*?(?=(?:\n\s*\d+\.\s+)|$)/g) || [];
  if (numberedEntries.length) return numberedEntries.length;
  const semicolonOrLineEntries = section
    .split(/;|\n/)
    .map((entry) => requireString(entry).replace(/^\d+[\).\s-]*/, "").trim())
    .filter(Boolean);
  if (semicolonOrLineEntries.length > 1) return semicolonOrLineEntries.length;
  return section.trim() ? 1 : 0;
}

function getSharedSolutionDeliveryCount(record: Record<string, unknown> | null | undefined) {
  if (!record) return 0;
  return Math.max(
    parseNumber(record.solutions_shared_count, 0),
    countSharedSolutionsFromNotes(record.curation_notes),
  );
}

function extractHttpLinks(value: unknown) {
  return uniqueStrings(requireString(value).match(/https?:\/\/[^\s,;)"']+/gi) || []);
}

function buildSeekerStatusStyle(styleId: string, fontColor: string, fillColor: string) {
  return `<Style ss:ID="${styleId}"><Alignment ss:Horizontal="Left" ss:Vertical="Top" ss:WrapText="1"/><Font ss:FontName="Calibri" ss:Size="11" ss:Color="${fontColor}"/><Interior ss:Color="${fillColor}" ss:Pattern="Solid"/><Borders><Border ss:Position="Bottom" ss:LineStyle="Continuous" ss:Weight="1" ss:Color="#D9D9D9"/><Border ss:Position="Left" ss:LineStyle="Continuous" ss:Weight="1" ss:Color="#D9D9D9"/><Border ss:Position="Right" ss:LineStyle="Continuous" ss:Weight="1" ss:Color="#D9D9D9"/><Border ss:Position="Top" ss:LineStyle="Continuous" ss:Weight="1" ss:Color="#D9D9D9"/></Borders></Style>`;
}

function buildStyledTrackerHtml({
  seekerLabel,
  titleLabel = "Request Tracker Sheet",
  identityColumnLabel = "Curator",
  identityValueResolver,
  totalNeeds,
  solutionProviderNeeded,
  seekerResponsePending,
  solutionsImplemented,
  needs,
}: {
  seekerLabel: string;
  titleLabel?: string;
  identityColumnLabel?: string;
  identityValueResolver?: (need: Record<string, unknown>) => string | null;
  totalNeeds: number;
  solutionProviderNeeded: number;
  seekerResponsePending: number;
  solutionsImplemented: number;
  needs: Array<Record<string, unknown>>;
}) {
  const generatedOn = new Date().toLocaleString("en-IN", { timeZone: "Asia/Kolkata" });
  const emptyCell = () => '<Cell ss:StyleID="Empty"/>';
  const labelCell = (value: unknown, styleId: string) =>
    `<Cell ss:StyleID="${styleId}"><Data ss:Type="String">${escapeExcelXml(value)}</Data></Cell>`;
  const valueCell = (value: unknown, styleId: string, type = "String") =>
    value === "" || value === undefined || value === null
      ? emptyCell()
      : `<Cell ss:StyleID="${styleId}"><Data ss:Type="${type}">${escapeExcelXml(value)}</Data></Cell>`;
  const dataCell = (value: unknown, styleId: string) => {
    const text = requireString(value);
    if (!text) return emptyCell();
    return `<Cell ss:StyleID="${styleId}"><Data ss:Type="String">${escapeExcelXml(value)}</Data></Cell>`;
  };

  const dStyle = (need: Record<string, unknown>) => {
    const s = requireString(need.status).toLowerCase();
    if (s === "accepted") return "StAccepted";
    if (s === "closed") return "StClosed";
    return "BodyBordered";
  };
  const eStyle = (need: Record<string, unknown>) => {
    const s = requireString(need.internal_status).toLowerCase();
    if (s.includes("connection made")) return "StConnMade";
    if (s.includes("need solution")) return "StNeedSol";
    if (s.includes("blocked")) return "StBlocked";
    if (s === "complete") return "StClosed";
    return "BodyBordered";
  };
  const fStyle = (need: Record<string, unknown>) => {
    const s = requireString(need.next_action).toLowerCase();
    if (s === "follow up with seeker") return "StFollowUp";
    return "StOtherAction";
  };
  const gStyle = (need: Record<string, unknown>) => {
    const s = requireString(need.seeker_provider_agreement).toLowerCase();
    if (!s) return "StNoAgree";
    if (s === "agreement completed") return "StAgreeDone";
    if (s.includes("no agreement")) return "StNoAgree";
    return "StAgreeOther";
  };

  const safeStr = (v: unknown) => v === null || v === undefined || v === "" ? null : requireString(v);
  const makeCell = (col: number, value: unknown, styleId: string, type = "String") => {
    if (value === null || value === undefined || value === "") {
      return `<Cell ss:Index="${col}" ss:StyleID="Empty"/>`;
    }
    return `<Cell ss:Index="${col}" ss:StyleID="${styleId}"><Data ss:Type="${type}">${escapeExcelXml(value)}</Data></Cell>`;
  };

  const dataRows = needs.map((need, index) => {
    const solutions = buildSeekerSolutionEntries(need.curation_notes);
    const curator = need.gre_mis_curators && typeof need.gre_mis_curators === "object"
      ? need.gre_mis_curators as Record<string, unknown>
      : {};
    const curatorName = safeStr(curator.display_name) || safeStr(curator.email) || safeStr(need.curator_name);
    const seekerName = safeStr(need.organization_name) || safeStr(need.contact_person) || safeStr(need.seeker_email);
    const identityValue = identityValueResolver?.(need) || (identityColumnLabel.toLowerCase() === "seeker" ? seekerName : curatorName);
    return `
    <Row ss:AutoFitHeight="0" ss:Height="80">
      ${makeCell(1, index + 1, "Serial", "Number")}
      ${makeCell(2, safeStr(need.problem_statement), "BodyBordered")}
      ${makeCell(3, safeStr(solutions), "BodyBordered")}
      ${makeCell(4, identityValue, "BodyBordered")}
      ${makeCell(5, safeStr(need.status), dStyle(need))}
      ${makeCell(6, safeStr(need.internal_status), eStyle(need))}
      ${makeCell(7, safeStr(need.next_action), fStyle(need))}
      ${makeCell(8, safeStr(need.seeker_provider_agreement), gStyle(need))}
      ${makeCell(9, null, "BodyNoBorder")}
    </Row>`;
  }).join("");

  return `<?xml version="1.0" encoding="UTF-8"?>
<?mso-application progid="Excel.Sheet"?>
<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet"
 xmlns:o="urn:schemas-microsoft-com:office:office"
 xmlns:x="urn:schemas-microsoft-com:office:excel"
 xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet"
 xmlns:html="http://www.w3.org/TR/REC-html40">
  <DocumentProperties xmlns="urn:schemas-microsoft-com:office:office">
    <Title>${escapeExcelXml(titleLabel)} - ${escapeExcelXml(seekerLabel)}</Title>
    <Author>GRE MIS</Author>
    <Created>${new Date().toISOString()}</Created>
  </DocumentProperties>
  <Styles>
    <Style ss:ID="Default" ss:Name="Normal">
      <Alignment ss:Vertical="Top"/>
      <Font ss:FontName="Calibri" ss:Size="11" ss:Color="#333333"/>
    </Style>
    <Style ss:ID="Empty"/>
    <Style ss:ID="HeaderCenter">
      <Alignment ss:Horizontal="Center" ss:Vertical="Center" ss:WrapText="1"/>
      <Font ss:FontName="Calibri" ss:Size="11" ss:Bold="1" ss:Color="#333333"/>
      <Interior ss:Color="#F2F2F2" ss:Pattern="Solid"/>
      <Borders><Border ss:Position="Bottom" ss:LineStyle="Continuous" ss:Weight="1" ss:Color="#D9D9D9"/><Border ss:Position="Left" ss:LineStyle="Continuous" ss:Weight="1" ss:Color="#D9D9D9"/><Border ss:Position="Right" ss:LineStyle="Continuous" ss:Weight="1" ss:Color="#D9D9D9"/><Border ss:Position="Top" ss:LineStyle="Continuous" ss:Weight="1" ss:Color="#D9D9D9"/></Borders>
    </Style>
    <Style ss:ID="TitleLabel">
      <Alignment ss:Horizontal="Left" ss:Vertical="Center"/>
      <Font ss:FontName="Calibri" ss:Size="12" ss:Bold="1" ss:Color="#333333"/>
    </Style>
    <Style ss:ID="TitleValue">
      <Alignment ss:Horizontal="Left" ss:Vertical="Center"/>
      <Font ss:FontName="Calibri" ss:Size="12" ss:Color="#333333"/>
    </Style>
    <Style ss:ID="SummaryGrey">
      <Alignment ss:Horizontal="Left" ss:Vertical="Center"/>
      <Font ss:FontName="Calibri" ss:Size="11" ss:Bold="1" ss:Color="#333333"/>
      <Interior ss:Color="#F2F2F2" ss:Pattern="Solid"/>
      <Borders><Border ss:Position="Bottom" ss:LineStyle="Continuous" ss:Weight="1" ss:Color="#D9D9D9"/><Border ss:Position="Left" ss:LineStyle="Continuous" ss:Weight="1" ss:Color="#D9D9D9"/><Border ss:Position="Right" ss:LineStyle="Continuous" ss:Weight="1" ss:Color="#D9D9D9"/><Border ss:Position="Top" ss:LineStyle="Continuous" ss:Weight="1" ss:Color="#D9D9D9"/></Borders>
    </Style>
    <Style ss:ID="SummaryValueGrey">
      <Alignment ss:Horizontal="Center" ss:Vertical="Center"/>
      <Font ss:FontName="Calibri" ss:Size="11" ss:Bold="1" ss:Color="#333333"/>
      <Interior ss:Color="#F2F2F2" ss:Pattern="Solid"/>
      <Borders><Border ss:Position="Bottom" ss:LineStyle="Continuous" ss:Weight="1" ss:Color="#D9D9D9"/><Border ss:Position="Left" ss:LineStyle="Continuous" ss:Weight="1" ss:Color="#D9D9D9"/><Border ss:Position="Right" ss:LineStyle="Continuous" ss:Weight="1" ss:Color="#D9D9D9"/><Border ss:Position="Top" ss:LineStyle="Continuous" ss:Weight="1" ss:Color="#D9D9D9"/></Borders>
    </Style>
    <Style ss:ID="SummaryBlue">
      <Alignment ss:Horizontal="Left" ss:Vertical="Center"/>
      <Font ss:FontName="Calibri" ss:Size="11" ss:Bold="1" ss:Color="#333333"/>
      <Interior ss:Color="#D6E4F0" ss:Pattern="Solid"/>
      <Borders><Border ss:Position="Bottom" ss:LineStyle="Continuous" ss:Weight="1" ss:Color="#D9D9D9"/><Border ss:Position="Left" ss:LineStyle="Continuous" ss:Weight="1" ss:Color="#D9D9D9"/><Border ss:Position="Right" ss:LineStyle="Continuous" ss:Weight="1" ss:Color="#D9D9D9"/><Border ss:Position="Top" ss:LineStyle="Continuous" ss:Weight="1" ss:Color="#D9D9D9"/></Borders>
    </Style>
    <Style ss:ID="SummaryValueBlue">
      <Alignment ss:Horizontal="Center" ss:Vertical="Center"/>
      <Font ss:FontName="Calibri" ss:Size="11" ss:Bold="1" ss:Color="#333333"/>
      <Interior ss:Color="#D6E4F0" ss:Pattern="Solid"/>
      <Borders><Border ss:Position="Bottom" ss:LineStyle="Continuous" ss:Weight="1" ss:Color="#D9D9D9"/><Border ss:Position="Left" ss:LineStyle="Continuous" ss:Weight="1" ss:Color="#D9D9D9"/><Border ss:Position="Right" ss:LineStyle="Continuous" ss:Weight="1" ss:Color="#D9D9D9"/><Border ss:Position="Top" ss:LineStyle="Continuous" ss:Weight="1" ss:Color="#D9D9D9"/></Borders>
    </Style>
    <Style ss:ID="SummaryOrange">
      <Alignment ss:Horizontal="Left" ss:Vertical="Center"/>
      <Font ss:FontName="Calibri" ss:Size="11" ss:Bold="1" ss:Color="#333333"/>
      <Interior ss:Color="#FCE4D6" ss:Pattern="Solid"/>
      <Borders><Border ss:Position="Bottom" ss:LineStyle="Continuous" ss:Weight="1" ss:Color="#D9D9D9"/><Border ss:Position="Left" ss:LineStyle="Continuous" ss:Weight="1" ss:Color="#D9D9D9"/><Border ss:Position="Right" ss:LineStyle="Continuous" ss:Weight="1" ss:Color="#D9D9D9"/><Border ss:Position="Top" ss:LineStyle="Continuous" ss:Weight="1" ss:Color="#D9D9D9"/></Borders>
    </Style>
    <Style ss:ID="SummaryValueOrange">
      <Alignment ss:Horizontal="Center" ss:Vertical="Center"/>
      <Font ss:FontName="Calibri" ss:Size="11" ss:Bold="1" ss:Color="#333333"/>
      <Interior ss:Color="#FCE4D6" ss:Pattern="Solid"/>
      <Borders><Border ss:Position="Bottom" ss:LineStyle="Continuous" ss:Weight="1" ss:Color="#D9D9D9"/><Border ss:Position="Left" ss:LineStyle="Continuous" ss:Weight="1" ss:Color="#D9D9D9"/><Border ss:Position="Right" ss:LineStyle="Continuous" ss:Weight="1" ss:Color="#D9D9D9"/><Border ss:Position="Top" ss:LineStyle="Continuous" ss:Weight="1" ss:Color="#D9D9D9"/></Borders>
    </Style>
    <Style ss:ID="SummaryGreen">
      <Alignment ss:Horizontal="Left" ss:Vertical="Center"/>
      <Font ss:FontName="Calibri" ss:Size="11" ss:Bold="1" ss:Color="#333333"/>
      <Interior ss:Color="#E2EFDA" ss:Pattern="Solid"/>
      <Borders><Border ss:Position="Bottom" ss:LineStyle="Continuous" ss:Weight="1" ss:Color="#D9D9D9"/><Border ss:Position="Left" ss:LineStyle="Continuous" ss:Weight="1" ss:Color="#D9D9D9"/><Border ss:Position="Right" ss:LineStyle="Continuous" ss:Weight="1" ss:Color="#D9D9D9"/><Border ss:Position="Top" ss:LineStyle="Continuous" ss:Weight="1" ss:Color="#D9D9D9"/></Borders>
    </Style>
    <Style ss:ID="SummaryValueGreen">
      <Alignment ss:Horizontal="Center" ss:Vertical="Center"/>
      <Font ss:FontName="Calibri" ss:Size="11" ss:Bold="1" ss:Color="#333333"/>
      <Interior ss:Color="#E2EFDA" ss:Pattern="Solid"/>
      <Borders><Border ss:Position="Bottom" ss:LineStyle="Continuous" ss:Weight="1" ss:Color="#D9D9D9"/><Border ss:Position="Left" ss:LineStyle="Continuous" ss:Weight="1" ss:Color="#D9D9D9"/><Border ss:Position="Right" ss:LineStyle="Continuous" ss:Weight="1" ss:Color="#D9D9D9"/><Border ss:Position="Top" ss:LineStyle="Continuous" ss:Weight="1" ss:Color="#D9D9D9"/></Borders>
    </Style>
    <Style ss:ID="BodyBordered">
      <Alignment ss:Horizontal="Left" ss:Vertical="Top" ss:WrapText="1"/>
      <Font ss:FontName="Calibri" ss:Size="11" ss:Color="#333333"/>
      <Borders><Border ss:Position="Bottom" ss:LineStyle="Continuous" ss:Weight="1" ss:Color="#D9D9D9"/><Border ss:Position="Left" ss:LineStyle="Continuous" ss:Weight="1" ss:Color="#D9D9D9"/><Border ss:Position="Right" ss:LineStyle="Continuous" ss:Weight="1" ss:Color="#D9D9D9"/><Border ss:Position="Top" ss:LineStyle="Continuous" ss:Weight="1" ss:Color="#D9D9D9"/></Borders>
    </Style>
    <Style ss:ID="BodyNoBorder">
      <Alignment ss:Horizontal="Left" ss:Vertical="Top" ss:WrapText="1"/>
      <Font ss:FontName="Calibri" ss:Size="11" ss:Color="#333333"/>
    </Style>
    <Style ss:ID="Serial">
      <Alignment ss:Horizontal="Center" ss:Vertical="Center"/>
      <Font ss:FontName="Calibri" ss:Size="11" ss:Bold="1" ss:Color="#333333"/>
      <Borders><Border ss:Position="Bottom" ss:LineStyle="Continuous" ss:Weight="1" ss:Color="#D9D9D9"/><Border ss:Position="Left" ss:LineStyle="Continuous" ss:Weight="1" ss:Color="#D9D9D9"/><Border ss:Position="Right" ss:LineStyle="Continuous" ss:Weight="1" ss:Color="#D9D9D9"/><Border ss:Position="Top" ss:LineStyle="Continuous" ss:Weight="1" ss:Color="#D9D9D9"/></Borders>
    </Style>
    ${buildSeekerStatusStyle("StAccepted", "#333333", "#FFF2CC")}
    ${buildSeekerStatusStyle("StClosed", "#333333", "#E2EFDA")}
    ${buildSeekerStatusStyle("StConnMade", "#333333", "#D6E4F0")}
    ${buildSeekerStatusStyle("StNeedSol", "#333333", "#FFF2CC")}
    ${buildSeekerStatusStyle("StBlocked", "#333333", "#FCE4EC")}
    ${buildSeekerStatusStyle("StFollowUp", "#333333", "#FFF2CC")}
    ${buildSeekerStatusStyle("StOtherAction", "#333333", "#FCE4EC")}
    ${buildSeekerStatusStyle("StAgreeDone", "#333333", "#E2EFDA")}
    ${buildSeekerStatusStyle("StNoAgree", "#333333", "#FCE4EC")}
    ${buildSeekerStatusStyle("StAgreeOther", "#333333", "#FFF2CC")}
  </Styles>
  <Worksheet ss:Name="Tracker">
    <Table ss:ExpandedColumnCount="9" ss:ExpandedRowCount="${needs.length + 10}" x:FullColumns="1" x:FullRows="1"
           ss:DefaultRowHeight="16">
      <Column ss:Width="30.48"/>
      <Column ss:Width="376.63"/>
      <Column ss:Width="298.37"/>
      <Column ss:Width="132"/>
      <Column ss:Width="108.11"/>
      <Column ss:Width="144.37"/>
      <Column ss:Width="138.63"/>
      <Column ss:Width="152"/>
      <Column ss:Width="188.26"/>
      <Row ss:Height="24">
        ${emptyCell()}
        ${labelCell(titleLabel, "TitleLabel")}
        ${labelCell(seekerLabel, "TitleValue")}
      </Row>
      <Row ss:Height="20">
        ${emptyCell()}
        ${labelCell("Generated On", "TitleLabel")}
        ${labelCell(generatedOn, "TitleValue")}
      </Row>
      <Row ss:Height="10"><Cell ss:StyleID="Empty"/></Row>
      <Row ss:Height="24">
        ${emptyCell()}
        ${labelCell("Total Needs Logged", "SummaryGrey")}
        ${valueCell(totalNeeds, "SummaryValueGrey", "Number")}
      </Row>
      <Row ss:Height="24">
        ${emptyCell()}
        ${labelCell("Solution Provider Needed", "SummaryBlue")}
        ${valueCell(solutionProviderNeeded, "SummaryValueBlue", "Number")}
      </Row>
      <Row ss:Height="24">
        ${emptyCell()}
        ${labelCell("Solution Provider Connected, Seeker Response Pending", "SummaryOrange")}
        ${valueCell(seekerResponsePending, "SummaryValueOrange", "Number")}
      </Row>
      <Row ss:Height="24">
        ${emptyCell()}
        ${labelCell("Solutions Implemented", "SummaryGreen")}
        ${valueCell(solutionsImplemented, "SummaryValueGreen", "Number")}
      </Row>
      <Row ss:Height="10"><Cell ss:StyleID="Empty"/></Row>
      <Row ss:Height="28">
        ${labelCell("Sr", "HeaderCenter")}
        ${labelCell("Request", "HeaderCenter")}
        ${labelCell("Solution Shared", "HeaderCenter")}
        ${labelCell(identityColumnLabel, "HeaderCenter")}
        ${labelCell("Status", "HeaderCenter")}
        ${labelCell("Internal Status", "HeaderCenter")}
        ${labelCell("Next Action", "HeaderCenter")}
        ${labelCell("Seeker-Provider Agreement", "HeaderCenter")}
        ${labelCell("Comments", "HeaderCenter")}
      </Row>
      ${dataRows}
    </Table>
    <WorksheetOptions xmlns="urn:schemas-microsoft-com:office:excel">
      <FreezePanes/>
      <FrozenNoSplit/>
      <SplitHorizontal>9</SplitHorizontal>
      <TopRowBottomPane>9</TopRowBottomPane>
      <ActivePane>2</ActivePane>
    </WorksheetOptions>
  </Worksheet>
</Workbook>`;
}

async function loginToGreWithCredentials(credentials: GreLoginCredentials): Promise<string> {
  if (!credentials.userLogin || !credentials.password || !credentials.tenantLogin) {
    throw new Error("GRE login credentials are incomplete in Supabase secrets.");
  }
  const controller = new AbortController();
  const timeoutId = setTimeout(() => controller.abort(), 15000);
  try {
    const response = await fetch(`${greLoginBaseUrl}/commons-iam-service/api/v1/obo/cross/login`, {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
        Origin: greSiteOrigin,
        Referer: `${greSiteOrigin}/`,
      },
      body: JSON.stringify({
        userLogin: credentials.userLogin,
        tenantLogin: credentials.tenantLogin,
        password: credentials.password,
      }),
      signal: controller.signal,
    });
    clearTimeout(timeoutId);
    const data = await response.json().catch(() => null);
    const sessionId = requireString(data?.sessionId);
    if (!response.ok || !sessionId) {
      throw new GreAuthenticationRejectedError(data?.error?.message || data?.message || "GRE login failed.");
    }
    return sessionId;
  } catch (err) {
    clearTimeout(timeoutId);
    if ((err as Error)?.name === "AbortError") {
      throw new Error("GRE login timed out after 15 seconds. Check credentials and network.");
    }
    throw err;
  }
}

async function loginToGre(): Promise<string> {
  return loginToGreWithCredentials({
    userLogin: greGovernorLogin,
    tenantLogin: greGovernorTenant,
    password: greGovernorPassword,
  });
}

async function loginToGreForTrader(
  ctx: { greTraderId: string; tenantLoginCandidate: string },
  localOfferingId: string,
  actorEmail: string,
  passwordOverride = "",
): Promise<string> {
  const credentials = getGreTraderCredentials(ctx.greTraderId, ctx.tenantLoginCandidate, passwordOverride);
  try {
    const sid = await loginToGreWithCredentials(credentials);
    await logGreSyncEvent({
      localOfferingId,
      action: "login_retry",
      step: "trader_login",
      httpStatus: 200,
      actorEmail,
      errorSanitised: JSON.stringify({ traderId: ctx.greTraderId, tenantLogin: credentials.tenantLogin, result: "ok" }),
    }).catch(() => {});
    return sid;
  } catch (err) {
    const message = err instanceof Error ? err.message : String(err);
    await logGreSyncEvent({
      localOfferingId,
      action: "login_retry",
      step: "trader_login",
      httpStatus: 0,
      actorEmail,
      errorSanitised: JSON.stringify({ traderId: ctx.greTraderId, tenantLogin: credentials.tenantLogin, error: message.slice(0, 300) }),
    }).catch(() => {});
    if (err instanceof GreAuthenticationRejectedError) {
      throw new GreTraderPasswordRequiredError(ctx.greTraderId, credentials.tenantLogin);
    }
    throw err;
  }
}

async function fetchGreReportWorkbook(reportName: string, limitRowCount: number, filePrefix: string, limitOffset = 0) {
  const sessionId = await loginToGre();
  const params = `MARKET_ID=${greMarketId}--LIMIT_OFFSET=${Math.max(0, limitOffset)}--LIMIT_ROW_COUNT=${limitRowCount}`;
  const response = await fetch(
    `${greLoginBaseUrl}/commons-report-service/api/v1/datasets/name/${encodeURIComponent(reportName)}/execute/download?fileType=EXCEL&param=${encodeURIComponent(params)}`,
    {
      headers: {
        "x-sessionid": sessionId,
        Accept: "application/octet-stream, application/vnd.openxmlformats-officedocument.spreadsheetml.sheet, */*",
        Origin: greSiteOrigin,
        Referer: `${greSiteOrigin}/`,
      },
    },
  );
  if (!response.ok) {
    const message = await response.text().catch(() => "");
    throw new Error(message || `GRE report download failed for ${reportName}.`);
  }
  const buffer = await response.arrayBuffer();
  return {
    buffer,
    fileName: `${filePrefix}_${Date.now()}.xlsx`,
  };
}

function normalizeComparable(value: unknown) {
  return requireString(value).toLowerCase().replace(/[^a-z0-9]+/g, " ").trim();
}

const greRefDataCache = new Map<string, Record<string, unknown>[]>();
const greProductRefDataCache = new Map<string, Record<string, unknown>[]>();
const greProductRefHierarchyCache = new Map<string, Record<string, unknown>[]>();
let greTenantUsersCache: Record<string, unknown>[] | null = null;

const greServiceSpecTemplate = [
  { id: 74, sequence: 1, paramName: "Trainer Name", specificationCode: "SO_RESOURCE_PERSON_NAME", groupCode: "SPECIFICATION_GROUP.RESOURCE_PERSON_CONTACT", dataType: "TEXT", isMandatory: true, isMultiValued: false },
  { id: 75, sequence: 2, paramName: "Trainer Email Address", specificationCode: "SO_RESOURCE_PERSON_EMAIL", groupCode: "SPECIFICATION_GROUP.RESOURCE_PERSON_CONTACT", dataType: "TEXT", isMandatory: true, isMultiValued: false },
  { id: 72, sequence: 3, paramName: "Languages", specificationCode: "SOLUTION_LANGUAGE", groupCode: "SPECIFICATION_GROUP.SOLUTION", dataType: "CHIP", isMandatory: true, isMultiValued: true, customRefClass: "CLASS.TRAINING_LANGUAGE" },
  { id: 73, sequence: 4, paramName: "Geographies", specificationCode: "SOLUTION_GEOGRAPHIES", groupCode: "SPECIFICATION_GROUP.SOLUTION", dataType: "LOCATION", isMandatory: true, isMultiValued: true },
  { id: 76, sequence: 5, paramName: "Trainer Phone Number", specificationCode: "SO_RESOURCE_PERSON_PHONE", groupCode: "SPECIFICATION_GROUP.RESOURCE_PERSON_CONTACT", dataType: "TEXT", isMandatory: true, isMultiValued: false },
  { id: 77, sequence: 6, paramName: "Trainer Details", specificationCode: "SO_TRAINER_DETAILS", groupCode: "SPECIFICATION_GROUP.RESOURCE_PERSON_CONTACT", dataType: "RICH_TEXT", isMandatory: true, isMultiValued: false },
  { id: 78, sequence: 7, paramName: "Duration", specificationCode: "SO_DURATION", groupCode: "SPECIFICATION_GROUP.SERVICE_OFFERINGS", dataType: "DURATION", isMandatory: true, isMultiValued: false, customRefClass: "CLASS.TRAINING_DURATION" },
  { id: 79, sequence: 8, paramName: "Prerequisites - Participants and Training", specificationCode: "SO_PR_PARTICIPANTS_AND_TRAINING_LOCATION", groupCode: "SPECIFICATION_GROUP.SERVICE_OFFERINGS", dataType: "TEXT_AREA", isMandatory: true, isMultiValued: false },
  { id: 95, sequence: 9, paramName: "Location Availability", specificationCode: "SO_LOCATION_AVAILABILITY", groupCode: "SPECIFICATION_GROUP.SERVICE_OFFERINGS", dataType: "CHIP", isMandatory: true, isMultiValued: true, customRefClass: "CLASS.SERVICE_LOCATION_AVAILABILITY" },
  { id: 82, sequence: 10, paramName: "Cost", specificationCode: "SO_COST", groupCode: "SPECIFICATION_GROUP.SERVICE_OFFERINGS", dataType: "COST_WITH_SPEC", isMandatory: true, isMultiValued: false, customRefClass: "CLASS.COST_SPEC" },
  { id: 94, sequence: 11, paramName: "Remarks on Cost", specificationCode: "SO_COST_REMARKS", groupCode: "SPECIFICATION_GROUP.SERVICE_OFFERINGS", dataType: "TEXT", isMandatory: false, isMultiValued: false },
  { id: 83, sequence: 12, paramName: "Support post Service", specificationCode: "SO_SUPPORT_POST_SERVICE", groupCode: "SPECIFICATION_GROUP.SUPPORT_POST_SERVICE_AND_COST", dataType: "CHIP", isMandatory: true, isMultiValued: false, customRefClass: "CLASS.POST_SERVICE" },
  { id: 84, sequence: 13, paramName: "Support post Service Cost", specificationCode: "SO_SUPPORT_POST_SERVICE_COST", groupCode: "SPECIFICATION_GROUP.SUPPORT_POST_SERVICE_AND_COST", dataType: "CHIP", isMandatory: true, isMultiValued: false, customRefClass: "CLASS.POST_SERVICE_COST" },
  { id: 85, sequence: 14, paramName: "Is it offered - Online or Offline?", specificationCode: "SO_OFFERED_ONLINE_OR_OFFLINE", groupCode: "SPECIFICATION_GROUP.SERVICE_OFFERINGS", dataType: "CHIP", isMandatory: true, isMultiValued: false, customRefClass: "CLASS.SESSION_AVAILABILITY" },
  { id: 86, sequence: 15, paramName: "Certification Offered", specificationCode: "SO_CERTIFICATION_OFFERED", groupCode: "SPECIFICATION_GROUP.SERVICE_OFFERINGS", dataType: "CHIP", isMandatory: true, isMultiValued: false, customRefClass: "CLASS.CERTIFICATION" },
  { id: 87, sequence: 16, paramName: "Service offering Brochure", specificationCode: "SO_SERVICE_OFFERING_BROCHURE", groupCode: "SPECIFICATION_GROUP.SERVICE_OFFERINGS", dataType: "ATTACHMENT", isMandatory: false, isMultiValued: true },
];

const greServiceOfferingSubtypeFallbacks: Record<string, string> = {
  "training": "OFFERINGS_CATEGORY.TRAINING",
  "consulting": "OFFERINGS_CATEGORY.CONSULTING",
  "consulting mentoring": "OFFERINGS_CATEGORY.CONSULTING",
  "consulting mentoring.": "OFFERINGS_CATEGORY.CONSULTING",
  "mentoring": "OFFERINGS_CATEGORY.MENTORING",
  "financial support": "OFFERINGS_CATEGORY.FINANCIAL_SUPPORT",
  "market support": "OFFERINGS_CATEGORY.MARKET_SUPPORT",
  "technology transfer": "OFFERINGS_CATEGORY.TECHNOLOGY_TRANSFER",
};

const greOfferingTypeAliases: Record<string, string[]> = {
  "raw material": ["Raw Material Supply", "Raw Material", "Material Supply"],
  "raw material supply": ["Raw material", "Raw Material", "Material Supply"],
  "product bought": ["Product/Raw Material Bought", "Product Raw Material Bought", "Raw Material Bought"],
  "product raw material bought": ["Product/Raw Material Bought", "Product bought", "Raw Material Bought"],
  "machinery": ["Machine", "Machinery"],
  "plant setup": ["Plant Setup", "Plant setup"],
  "sop manuals": ["SOP Manuals", "Sop manuals", "SOP / Manuals"],
  "videos": ["Videos", "Video"],
  "blogs": ["Blogs", "Blog"],
  "market reports": ["Market Reports", "Market Report"],
};

const greTrainingLanguageFallbacks: Record<string, string> = {
  "eng": "TRAINING_LANGUAGE.ENG",
  "english": "TRAINING_LANGUAGE.ENG",
  "hin": "TRAINING_LANGUAGE.HIN",
  "hindi": "TRAINING_LANGUAGE.HIN",
  "bengali": "TRAINING_LANGUAGE.BENGALI",
  "bangla": "TRAINING_LANGUAGE.BENGALI",
  "marathi": "TRAINING_LANGUAGE.MARATHI",
  "kannada": "TRAINING_LANGUAGE.KANNADA",
  "malayalam": "TRAINING_LANGUAGE.MALAYALAM",
  "tamil": "TRAINING_LANGUAGE.TAMIL",
  "telugu": "TRAINING_LANGUAGE.TELUGU",
  "odia": "TRAINING_LANGUAGE.ODIA",
  "oriya": "TRAINING_LANGUAGE.ODIA",
  "gujarati": "TRAINING_LANGUAGE.GUJARATI",
  "punjabi": "TRAINING_LANGUAGE.PUNJABI",
  "assamese": "TRAINING_LANGUAGE.ASSAMESE",
  "urdu": "TRAINING_LANGUAGE.URDU",
};

type GreUserResolution = {
  status: string;
  greUserId: number | null;
  greLoginName: string;
  message: string;
  profile?: Record<string, unknown> | null;
};

async function fetchGreJson(path: string, sessionId?: string) {
  const resolvedSessionId = sessionId || await loginToGre();
  const response = await fetch(`${greLoginBaseUrl}${path}`, {
    headers: {
      "x-sessionid": resolvedSessionId,
      Accept: "application/json, text/plain, */*",
      Origin: greSiteOrigin,
      Referer: `${greSiteOrigin}/`,
    },
  });
  const data = await response.json().catch(() => null);
  if (!response.ok) {
    throw new Error(data?.error?.message || data?.message || `GRE request failed for ${path}.`);
  }
  return { sessionId: resolvedSessionId, data };
}

async function requestGreGatewayJson(
  path: string,
  method = "GET",
  body?: unknown,
  sessionId?: string,
) {
  const resolvedSessionId = sessionId || await loginToGre();
  const payload = body === undefined ? undefined : JSON.stringify(body);
  const controller = new AbortController();
  const timeoutId = setTimeout(() => controller.abort(), 15000);
  try {
    const response = await fetch(`${greLoginBaseUrl}${path}`, {
      method,
      headers: {
        "x-sessionid": resolvedSessionId,
        Accept: "application/json, text/plain, */*",
        ...(payload ? { "Content-Type": "application/json" } : {}),
        Origin: greSiteOrigin,
        Referer: `${greSiteOrigin}/`,
      },
      body: payload,
      signal: controller.signal,
    });
    clearTimeout(timeoutId);
    const text = await response.text().catch(() => "");
    let data: unknown = null;
    if (text) {
      try {
        data = JSON.parse(text);
      } catch {
        data = text;
      }
    }
    if (!response.ok) {
      const parsed = (data && typeof data === "object") ? data as Record<string, unknown> : null;
      const shortMsg = requireString(parsed?.error?.message) ||
        requireString(parsed?.errorMessage) ||
        requireString(parsed?.message) ||
        requireString(data) ||
        "";
      const bodyPreview = typeof data === "string" ? data : JSON.stringify(data).slice(0, 2000);
      throw new Error(`${shortMsg} [${method} ${path} ${response.status}] GRE body: ${bodyPreview}`);
    }
    return { sessionId: resolvedSessionId, data };
  } catch (err) {
    clearTimeout(timeoutId);
    if ((err as Error)?.name === "AbortError") {
      throw new Error(`GRE API request timed out: ${method} ${path}`);
    }
    throw err;
  }
}

function extractGreReportRows(data: unknown): Record<string, unknown>[] {
  if (Array.isArray(data)) return data.filter((row) => row && typeof row === "object") as Record<string, unknown>[];
  if (!data || typeof data !== "object") return [];
  const record = data as Record<string, unknown>;
  const rows = Array.isArray(record.content)
    ? record.content
    : (record.data && typeof record.data === "object" && Array.isArray((record.data as Record<string, unknown>).content))
    ? (record.data as Record<string, unknown>).content
    : [];
  return rows.filter((row) => row && typeof row === "object") as Record<string, unknown>[];
}

async function verifyGreTraderSessionScope(sessionId: string, traderId: string) {
  const path = `/commons-report-service/api/v3/datasets/name/GET_SOLUTION_FOR_TENANT_OR_MARKET_GOVERNOR/execute?page=0&size=20&params=${encodeURIComponent(`MARKET_ID=${greMarketId}`)}`;
  const { data } = await requestGreGatewayJson(path, "GET", undefined, sessionId);
  const rows = extractGreReportRows(data);
  const visibleTraderIds = [...new Set(rows
    .map((row) => row.solutionTraderId === null || row.solutionTraderId === undefined ? "" : String(row.solutionTraderId).trim())
    .filter(Boolean))];
  if (traderId === greGovernorTraderId) {
    return {
      rowCount: rows.length,
      verifiedTraderId: traderId,
      scopeType: "market_governor",
      visibleTraderCount: visibleTraderIds.length,
      expectedTraderVisible: visibleTraderIds.includes(traderId),
    };
  }
  const unexpectedTraderIds = visibleTraderIds.filter((value) => value !== traderId);
  if (unexpectedTraderIds.length > 0) {
    throw new Error(`GRE trader session scope mismatch for trader ${traderId}.`);
  }
  return {
    rowCount: rows.length,
    verifiedTraderId: traderId,
    scopeType: "trader",
    visibleTraderCount: visibleTraderIds.length,
  };
}

async function findGreSolutionInGovernorReport(sessionId: string, solutionId: number) {
  const pageSize = 100;
  for (let page = 0; page < 25; page += 1) {
    const path = `/commons-report-service/api/v3/datasets/name/GET_SOLUTION_FOR_TENANT_OR_MARKET_GOVERNOR/execute?page=${page}&size=${pageSize}&params=${encodeURIComponent(`MARKET_ID=${greMarketId}`)}`;
    const { data } = await requestGreGatewayJson(path, "GET", undefined, sessionId);
    const rows = extractGreReportRows(data);
    const match = rows.find((row) => parseNumber(row.solutionId, 0) === solutionId);
    if (match) return match;
    if (rows.length < pageSize) break;
  }
  return null;
}

async function fetchGreProductRefData(classCode: string, sessionId?: string) {
  if (greProductRefDataCache.has(classCode)) return greProductRefDataCache.get(classCode) || [];
  const { data } = await requestGreGatewayJson(
    `/commons-product-service/api/v1/ref-data/class/${encodeURIComponent(classCode)}?direction=ASC&fetchContextDataOnly=false&languageCode=ENG&page=0&size=100`,
    "GET",
    undefined,
    sessionId,
  );
  const elements = Array.isArray((data as Record<string, unknown>)?.elements)
    ? ((data as Record<string, unknown>).elements as Record<string, unknown>[])
    : Array.isArray(data)
      ? data as Record<string, unknown>[]
      : [];
  greProductRefDataCache.set(classCode, elements);
  return elements;
}

async function fetchGreProductRefHierarchy(parentCode: string, sessionId?: string) {
  if (greProductRefHierarchyCache.has(parentCode)) return greProductRefHierarchyCache.get(parentCode) || [];
  const { data } = await requestGreGatewayJson(
    `/commons-product-service/api/v1/ref-data-hierarchy/parent?childClassCode=${encodeURIComponent("CLASS.OFFERINGS_CATEGORY")}&direction=ASC&fetchContextDataOnly=false&languageCode=ENG&page=0&size=100&parentCode=${encodeURIComponent(parentCode)}`,
    "GET",
    undefined,
    sessionId,
  );
  const elements = Array.isArray((data as Record<string, unknown>)?.elements)
    ? ((data as Record<string, unknown>).elements as Record<string, unknown>[])
    : Array.isArray(data)
      ? data as Record<string, unknown>[]
      : [];
  greProductRefHierarchyCache.set(parentCode, elements);
  return elements;
}

async function fetchGreTenantUsers(forceRefresh = false) {
  if (!forceRefresh && greTenantUsersCache) return greTenantUsersCache;
  const { data: countData } = await fetchGreJson(
    `/commons-report-service/api/v1/datasets/name/GET_USER_LIST_MARKIFY_COUNT/execute?params=${encodeURIComponent("ROLECODE=-1")}`,
  );
  const totalCount = Math.max(
    parseNumber((Array.isArray(countData) ? countData[0]?.totalCount : countData?.totalCount) ?? 0, 0),
    25,
  );
  const params = `ROLECODE=-1--SORT_BY=u.id--SORT_ORDER=desc--LIMIT_OFFSET=0--LIMIT_ROW_COUNT=${Math.min(totalCount + 10, 500)}`;
  const { data } = await fetchGreJson(
    `/commons-report-service/api/v1/datasets/name/GET_USER_LIST_MARKIFY/execute?params=${encodeURIComponent(params)}`,
  );
  greTenantUsersCache = Array.isArray(data) ? data as Record<string, unknown>[] : [];
  return greTenantUsersCache;
}

async function callGreCtld(path: string, method = "POST", body: unknown = {}) {
  const sessionId = await loginToGre();
  const payload = method === "POST" ? JSON.stringify(body) : undefined;
  const response = await fetch(`${greCtldBaseUrl}${path}`, {
    method,
    headers: {
      "x-sessionid": sessionId,
      ...(payload ? { "Content-Type": "application/json" } : {}),
      Accept: "application/json, text/plain, */*",
      Origin: greSiteOrigin,
      Referer: `${greSiteOrigin}/`,
    },
    body: payload,
  });
  const text = await response.text().catch(() => "");
  let data: Record<string, unknown> | null = null;
  if (text) {
    try {
      data = JSON.parse(text);
    } catch {
      data = { message: text };
    }
  }
  if (!response.ok) {
    throw new Error(data?.errorMessage || data?.message || data?.error?.message || `GRE CTLD ${method} failed for ${path}.`);
  }
  return data;
}

async function callGrePtld(path: string, method = "POST", body: unknown = {}) {
  const sessionId = await loginToGre();
  const payload = method === "POST" || method === "PUT" ? JSON.stringify(body) : undefined;
  const response = await fetch(`${grePtldBaseUrl}${path}`, {
    method,
    headers: {
      "x-sessionid": sessionId,
      ...(payload ? { "Content-Type": "application/json" } : {}),
      Accept: "application/json, text/plain, */*",
      Origin: greSiteOrigin,
      Referer: `${greSiteOrigin}/`,
    },
    body: payload,
  });
  const text = await response.text().catch(() => "");
  let data: Record<string, unknown> | null = null;
  if (text) {
    try {
      data = JSON.parse(text);
    } catch {
      data = { message: text };
    }
  }
  if (!response.ok) {
    throw new Error(data?.errorMessage || data?.message || data?.error?.message || `GRE PTLD ${method} failed for ${path}.`);
  }
  return {
    data,
    text,
    headers: response.headers,
  };
}

async function probeGreTenantLoginCandidates(loginName: string, tenantCandidates: string[]) {
  const normalized = requireString(loginName);
  if (!normalized) throw new Error("loginName is required.");
  const results: Array<{ tenantName: string; state: string; status: number; raw?: unknown }> = [];
  const seen = new Set<string>();
  for (const t of tenantCandidates) {
    const tn = String(t || "").trim();
    if (!tn || seen.has(tn)) continue;
    seen.add(tn);
    const path = `/commons-iam-service/api/v1/obo/register/check?tenantName=${encodeURIComponent(tn)}&loginName=${encodeURIComponent(normalized)}`;
    try {
      const resolvedSessionId = await loginToGre();
      const response = await fetch(`${greLoginBaseUrl}${path}`, {
        headers: {
          "x-sessionid": resolvedSessionId,
          Accept: "application/json, text/plain, */*",
          Origin: greSiteOrigin,
          Referer: `${greSiteOrigin}/`,
        },
      });
      const text = await response.text().catch(() => "");
      let parsed: unknown = null;
      try { parsed = text ? JSON.parse(text) : null; } catch { parsed = text; }
      const dataRecord = parsed && typeof parsed === "object" ? parsed as Record<string, unknown> : null;
      const rawMessage = dataRecord ? requireString((dataRecord.message as string)) : (typeof parsed === "string" ? parsed : "");
      const state = rawMessage ? rawMessage.toUpperCase() : "EMPTY_BODY";
      results.push({ tenantName: tn, state, status: response.status, raw: parsed });
    } catch (err) {
      const message = err instanceof Error ? err.message : String(err);
      results.push({ tenantName: tn, state: "EXCEPTION", status: 0, raw: { error: message.slice(0, 400) } });
    }
  }
  return results;
}

async function checkGreIdentity(loginName: string) {
  const normalized = requireString(loginName);
  if (!normalized) return "NOT_FOUND";
  const { data } = await fetchGreJson(
    `/commons-iam-service/api/v1/obo/register/check?tenantName=${encodeURIComponent(greMasterTenant)}&loginName=${encodeURIComponent(normalized)}`,
  );
  return requireString((data as Record<string, unknown>)?.message || data || "NOT_FOUND").toUpperCase();
}

function getRoleCodeForMisRole(role: string) {
  if (role === "admin") return `role.${greMasterTenant}.admin`;
  if (role === "curator") return `role.${greMasterTenant}.curator`;
  if (role === "moderator") return `role.${greMasterTenant}.user`;
  return `role.${greMasterTenant}.user`;
}

function isAdminLikeMisRole(role: string) {
  return ["admin", "moderator"].includes(requireString(role).toLowerCase());
}

function isModeratorMisRole(role: string) {
  return requireString(role).toLowerCase() === "moderator";
}

function normalizePhoneLogin(value: unknown) {
  return requireString(value).replace(/\D+/g, "");
}

function getUserNameParts(user: Record<string, unknown>) {
  const fullName = requireString(user.full_name) || requireString(user.first_name) || requireString(user.username);
  const pieces = fullName.split(/\s+/).filter(Boolean);
  const firstName = requireString(user.first_name) || pieces[0] || "GRE";
  const lastName = pieces.length > 1 ? pieces.slice(1).join(" ") : "User";
  return { fullName: fullName || `${firstName} ${lastName}`.trim(), firstName, lastName };
}

function getGreLoginCandidates(user: Record<string, unknown>) {
  const candidates = [
    requireString(user.gre_login_name),
    normalizePhoneLogin(user.phone),
    requireString(user.email).toLowerCase(),
  ].filter(Boolean);
  return uniqueStrings(candidates);
}

function getGreDirectoryMatchScore(user: Record<string, unknown>, profile: Record<string, unknown>, candidates: string[]) {
  let score = 0;
  const expectedRoleCode = getRoleCodeForMisRole(requireString(user.role).toLowerCase() || "user");
  const profileLogin = requireString(profile.Login).replace(/\D+/g, "");
  const profileContact = requireString(profile.Contact).replace(/\D+/g, "");
  const profileEmail = requireString(profile.Email).toLowerCase();
  const profileName = normalizeComparable(profile.UserName || profile.firstName || "");
  const profileRoles = requireString(profile.Code);

  for (const candidate of candidates) {
    const normalizedCandidate = candidate.toLowerCase();
    if (normalizedCandidate && normalizedCandidate === profileEmail) score += 6;
    if (candidate.replace(/\D+/g, "") && candidate.replace(/\D+/g, "") === profileLogin) score += 7;
    if (candidate.replace(/\D+/g, "") && candidate.replace(/\D+/g, "") === profileContact) score += 5;
  }

  const fullName = normalizeComparable(user.full_name || user.first_name || user.username || "");
  if (fullName && fullName === profileName) score += 3;
  if (profileRoles.includes(expectedRoleCode)) score += 4;
  return score;
}

function findGreDirectoryProfile(user: Record<string, unknown>, profiles: Record<string, unknown>[]) {
  const candidates = getGreLoginCandidates(user);
  let best: Record<string, unknown> | null = null;
  let bestScore = 0;
  for (const profile of profiles) {
    const score = getGreDirectoryMatchScore(user, profile, candidates);
    if (score > bestScore) {
      best = profile;
      bestScore = score;
    }
  }
  return bestScore >= 6 ? best : null;
}

function buildGreMappedPatch(user: Record<string, unknown>, profile: Record<string, unknown>) {
  const misRole = requireString(user.role).toLowerCase() || "user";
  const liveRole = getMisRoleFromGreProfile(profile);
  const expectedRoleCode = getRoleCodeForMisRole(misRole);
  const roleCodes = requireString(profile.Code)
    .split(",")
    .map((entry) => entry.trim())
    .filter(Boolean);
  const roleMatches = roleCodes.includes(expectedRoleCode);
  const patch: Record<string, unknown> = {
    gre_user_id: parseNumber(profile.id, 0) || null,
    gre_login_name: requireString(profile.Login) || requireString(profile.Contact) || requireString(user.gre_login_name) || null,
    gre_sync_status: roleMatches && liveRole === misRole ? "synced" : "mapped_role_separate",
    gre_sync_message: roleMatches && liveRole === misRole
      ? `GRE account mapped and GRE role also matches MIS role ${misRole}.`
      : `GRE account mapped. MIS role remains ${misRole}; GRE Website role remains ${requireString(profile.RoleName) || liveRole || "separate"}.`,
    gre_synced_at: new Date().toISOString(),
    gre_pending_role: null,
    gre_activation_mod_key: null,
    gre_activation_requested_at: null,
  };
  const email = requireString(profile.Email).toLowerCase();
  const phone = requireString(profile.Contact) || requireString(profile.Login);
  const firstName = requireString(profile.firstName);
  const fullName = requireString(profile.UserName) || firstName;
  if (email) patch.email = email;
  if (phone) patch.phone = phone;
  if (firstName) patch.first_name = firstName;
  if (fullName) patch.full_name = fullName;
  return patch;
}

function getMisRoleFromGreProfile(profile: Record<string, unknown>) {
  const codes = requireString(profile.Code).toLowerCase();
  const roleName = requireString(profile.RoleName).toLowerCase();
  if (codes.includes(`role.${greMasterTenant}.admin`) || /\badmin\b/.test(roleName)) return "admin";
  if (codes.includes(`role.${greMasterTenant}.curator`) || /\bcurator\b/.test(roleName)) return "curator";
  return "user";
}

function getGreRoleSetFromProfile(profile: Record<string, unknown>) {
  const codes = requireString(profile.Code).toLowerCase();
  const roleName = requireString(profile.RoleName).toLowerCase();
  const roles = new Set<string>();
  if (codes.includes(`role.${greMasterTenant}.admin`) || /\badmin\b/.test(roleName)) roles.add("admin");
  if (codes.includes(`role.${greMasterTenant}.curator`) || /\bcurator\b/.test(roleName)) roles.add("curator");
  if (codes.includes(`role.${greMasterTenant}.user`) || /\buser\b/.test(roleName) || roles.size === 0) roles.add("user");
  return roles;
}

function buildUniqueUsername(base: string, existingUsers: Record<string, unknown>[], greUserId: number) {
  const normalizedBase = requireString(base).toLowerCase().replace(/[^a-z0-9._-]/g, "") || `greuser${greUserId}`;
  const existing = new Set(existingUsers.map((user) => requireString(user.username).toLowerCase()).filter(Boolean));
  if (!existing.has(normalizedBase)) return normalizedBase;
  const withId = `${normalizedBase}${greUserId}`;
  if (!existing.has(withId)) return withId;
  let counter = 2;
  while (existing.has(`${normalizedBase}${counter}`)) counter += 1;
  return `${normalizedBase}${counter}`;
}

function findLocalUserForGreProfile(profile: Record<string, unknown>, users: Record<string, unknown>[]) {
  const greUserId = parseNumber(profile.id, 0);
  const email = requireString(profile.Email).toLowerCase();
  const phone = normalizePhoneLogin(profile.Contact || profile.Login);
  const fullName = normalizeComparable(profile.UserName || profile.firstName || "");

  return users.find((user) => {
    if (greUserId > 0 && Number(user.gre_user_id || 0) === greUserId) return true;
    if (email && requireString(user.email).toLowerCase() === email) return true;
    if (phone && normalizePhoneLogin(user.phone) === phone) return true;
    if (fullName && normalizeComparable(user.full_name || user.first_name || user.username || "") === fullName) return true;
    return false;
  }) || null;
}

async function createLocalUserFromGreProfile(profile: Record<string, unknown>, existingUsers: Record<string, unknown>[]) {
  const greRoles = getGreRoleSetFromProfile(profile);
  const role = greRoles.has("admin") ? "admin" : greRoles.has("curator") ? "curator" : "user";
  const greUserId = parseNumber(profile.id, 0);
  const firstName = requireString(profile.firstName) || requireString(profile.UserName).split(/\s+/).filter(Boolean)[0] || "GRE";
  const fullName = requireString(profile.UserName) || firstName;
  const email = requireString(profile.Email).toLowerCase() || `${normalizePhoneLogin(profile.Contact || profile.Login) || `gre${greUserId}`}@greenruraleconomy.in`;
  const phone = normalizePhoneLogin(profile.Contact || profile.Login) || null;
  const usernameBase =
    requireString(profile.firstName) ||
    requireString(profile.UserName).split(/\s+/).filter(Boolean)[0] ||
    email.split("@")[0] ||
    `greuser${greUserId}`;
  const username = buildUniqueUsername(usernameBase, existingUsers, greUserId);

  const { data: userId, error } = await adminClient.rpc("gre_mis_register_user", {
    p_username: username,
    p_first_name: firstName,
    p_full_name: fullName,
    p_email: email,
    p_phone: phone,
    p_password: greTemporaryUserPassword,
  });
  if (error) throw new Error(error.message);

  const { error: passwordError } = await adminClient.rpc("gre_mis_user_set_password", {
    p_user_id: userId,
    p_password: greTemporaryUserPassword,
    p_must_change_password: true,
  });
  if (passwordError) throw new Error(passwordError.message);

  const patch = buildGreMappedPatch(
    {
      id: userId,
      username,
      first_name: firstName,
      full_name: fullName,
      email,
      phone,
      role,
    },
    profile,
  );

  const { data: insertedUser, error: updateError } = await adminClient
    .from("gre_mis_users")
    .update({
      ...patch,
      role,
      must_change_password: true,
      is_active: true,
      updated_at: new Date().toISOString(),
    })
    .eq("id", userId)
    .select("id, username, first_name, full_name, email, phone, role, is_active, must_change_password, last_login_at, created_at, gre_user_id, gre_login_name, gre_sync_status, gre_sync_message, gre_synced_at, gre_pending_role, gre_activation_mod_key, gre_activation_requested_at")
    .single();
  if (updateError || !insertedUser) throw new Error(updateError?.message || "New GRE user could not be loaded into MIS.");

  if (greRoles.has("curator")) {
    await syncCanonicalCuratorRowForUser(
      insertedUser as Record<string, unknown>,
      greRoles.has("admin")
        ? "Created from GRE refresh with combined admin and curator access."
        : "Created from GRE refresh with curator access.",
    );
  }

  return insertedUser as Record<string, unknown>;
}

async function ensureMissingGreDirectoryUsers(users: Record<string, unknown>[], profiles: Record<string, unknown>[]) {
  const localUsers = [...users];
  let createdAny = false;

  for (const profile of profiles) {
    const greRoles = getGreRoleSetFromProfile(profile);
    if (!greRoles.has("curator") && !greRoles.has("admin")) continue;
    if (findLocalUserForGreProfile(profile, localUsers)) continue;
    const inserted = await createLocalUserFromGreProfile(profile, localUsers);
    localUsers.push(inserted);
    createdAny = true;
  }

  if (!createdAny) return localUsers;

  const { data: refreshedUsers, error } = await adminClient
    .from("gre_mis_users")
    .select("id, username, first_name, full_name, email, phone, role, is_active, must_change_password, last_login_at, created_at, gre_user_id, gre_login_name, gre_sync_status, gre_sync_message, gre_synced_at, gre_pending_role, gre_activation_mod_key, gre_activation_requested_at")
    .order("role", { ascending: true })
    .order("first_name", { ascending: true });
  if (error) throw new Error(error.message);
  return (refreshedUsers || []) as Record<string, unknown>[];
}

async function updateUserGreSyncFields(
  userId: string,
  patch: {
    gre_user_id?: number | null;
    gre_login_name?: string | null;
    gre_sync_status: string;
    gre_sync_message: string;
    gre_synced_at?: string | null;
    gre_pending_role?: string | null;
    gre_activation_mod_key?: string | null;
    gre_activation_requested_at?: string | null;
  },
) {
  const { error } = await adminClient.from("gre_mis_users").update({
    ...patch,
    updated_at: new Date().toISOString(),
  }).eq("id", userId);
  if (error) throw new Error(error.message);
}

async function resolveExistingGreUser(user: Record<string, unknown>): Promise<GreUserResolution> {
  if (
    requireString(user.gre_sync_status) === "awaiting_gre_activation" &&
    requireString(user.gre_pending_role) &&
    requireString(user.gre_activation_mod_key)
  ) {
    return {
      status: "awaiting_gre_activation",
      greUserId: parseNumber(user.gre_user_id, 0) || null,
      greLoginName: requireString(user.gre_login_name) || normalizePhoneLogin(user.phone) || requireString(user.email).toLowerCase(),
      message: requireString(user.gre_sync_message) || "GRE activation is pending OTP completion.",
    };
  }

  const storedGreUserId = Number(user.gre_user_id || 0);
  const directoryProfiles = await fetchGreTenantUsers();
  if (storedGreUserId > 0) {
    const liveProfile = directoryProfiles.find((profile) => parseNumber(profile.id, 0) === storedGreUserId) || null;
    if (liveProfile) {
      return {
        status: "mapped",
        greUserId: storedGreUserId,
        greLoginName: requireString(liveProfile.Login) || requireString(liveProfile.Contact) || requireString(user.gre_login_name) || normalizePhoneLogin(user.phone) || requireString(user.email).toLowerCase(),
        profile: liveProfile,
        message: "Using live GRE directory mapping.",
      };
    }
  }

  if (storedGreUserId > 0) {
    return {
      status: "mapped",
      greUserId: storedGreUserId,
      greLoginName: requireString(user.gre_login_name) || normalizePhoneLogin(user.phone) || requireString(user.email).toLowerCase(),
      message: "Using stored GRE user mapping.",
    };
  }

  const directoryProfile = findGreDirectoryProfile(user, directoryProfiles);
  if (directoryProfile) {
    const greUserId = parseNumber(directoryProfile.id, 0);
    const greLoginName = requireString(directoryProfile.Login) || requireString(directoryProfile.Contact) || getGreLoginCandidates(user)[0] || "";
    if (greUserId > 0) {
      return {
        status: "mapped",
        greUserId,
        greLoginName,
        profile: directoryProfile,
        message: `Resolved GRE user mapping for ${greLoginName}.`,
      };
    }
  }

  const candidates = getGreLoginCandidates(user);
  for (const candidate of candidates) {
    const state = await checkGreIdentity(candidate);
    if (state === "ACTIVE_USER" || state === "INACTIVE_USER") {
      return {
        status: "needs_mapping",
        greUserId: null,
        greLoginName: candidate,
        message: `A GRE account exists for ${candidate}, but its GRE user id is not mapped in MIS yet.`,
      };
    }
  }

  return {
    status: "needs_gre_account_creation",
    greUserId: null,
    greLoginName: candidates[0] || "",
    message: "No existing GRE user could be resolved for this MIS user. GRE account creation is still pending.",
  };
}

function buildGreUserCreatePayload(user: Record<string, unknown>, targetRole: string) {
  const loginName = normalizePhoneLogin(user.phone);
  const email = requireString(user.email).toLowerCase();
  const { firstName, lastName } = getUserNameParts(user);

  if (loginName.length < 10) {
    throw new Error("A valid phone number is required before this user can be created on GRE.");
  }
  if (!email) {
    throw new Error("A valid email is required before this user can be created on GRE.");
  }

  return {
    userDTO: {
      firstName,
      lastName,
      login: loginName,
    },
    password: greTemporaryUserPassword,
    userRoleCode: getRoleCodeForMisRole(targetRole),
    functionName: "CREATE",
    userAddressDTOList: [
      {
        primaryAddress: true,
        address: {
          line1: "Green Rural Economy",
          village: "NA",
          country: { id: 1 },
          state: { id: 1 },
          district: { id: 1 },
        },
      },
    ],
    userContactDTOList: [
      {
        primaryContact: true,
        contact: {
          contactType: { dataCode: "CONTACT_TYPE.MOBILE" },
          contactValue: loginName,
        },
      },
      {
        primaryContact: false,
        contact: {
          contactType: { dataCode: "CONTACT_TYPE.MAIL" },
          contactValue: email,
        },
      },
    ],
  };
}

function extractGreActivationModKey(payload: Record<string, unknown> | null, text: string, headers: Headers) {
  const headerValue = requireString(headers.get("modKey") || headers.get("modkey"));
  if (headerValue) return headerValue;
  const payloadValue = requireString(payload?.modKey || payload?.modkey || payload?.data?.modKey || payload?.data?.modkey);
  if (payloadValue) return payloadValue;
  const textMatch = text.match(/"modKey"\s*:\s*"([^"]+)"/i) || text.match(/modKey[:=]\s*([A-Za-z0-9_-]+)/i);
  return textMatch?.[1] || "";
}

function extractGreUserId(payload: Record<string, unknown> | null, text: string) {
  const direct = parseNumber(payload?.userId || payload?.id || payload?.userDTO?.id || payload?.data?.userId || payload?.data?.id || payload?.data?.userDTO?.id, 0);
  if (direct > 0) return direct;
  const textMatch = text.match(/"userId"\s*:\s*(\d+)/i) || text.match(/"id"\s*:\s*(\d+)/i);
  return textMatch ? Number(textMatch[1]) : 0;
}

async function createGreUserForRolePromotion(user: Record<string, unknown>, targetRole: string) {
  const loginName = normalizePhoneLogin(user.phone);
  const payload = buildGreUserCreatePayload(user, targetRole);
  try {
    const result = await callGrePtld("/api/workforce/userWrapper/v1", "POST", payload);
    const modKey = extractGreActivationModKey(result.data, result.text, result.headers);
    const greUserId = extractGreUserId(result.data, result.text);
    return {
      loginName,
      greUserId: greUserId > 0 ? greUserId : null,
      modKey: modKey || null,
      message: requireString(result.data?.message || result.data?.successMessage || result.text || `GRE account created for ${loginName}.`),
    };
  } catch (error) {
    const message = error instanceof Error ? error.message : String(error);
    if (/already exists/i.test(message)) {
      return {
        loginName,
        greUserId: null,
        modKey: null,
        message,
      };
    }
    throw error;
  }
}

async function activateGreUserWithOtp(greUserId: number, otp: string, modKey: string) {
  const sessionId = await loginToGre();
  const response = await fetch(
    `${greLoginBaseUrl}/commons-iam-service/api/v1/obo/activate-user?userId=${encodeURIComponent(String(greUserId))}`,
    {
      method: "POST",
      headers: {
        "x-sessionid": sessionId,
        modKey,
        otp,
        tenantName: greMasterTenant,
        Accept: "application/json, text/plain, */*",
        Origin: greSiteOrigin,
        Referer: `${greSiteOrigin}/`,
      },
      body: "{}",
    },
  );
  const text = await response.text().catch(() => "");
  if (!response.ok) {
    let parsed: Record<string, unknown> | null = null;
    if (text) {
      try {
        parsed = JSON.parse(text);
      } catch {
        parsed = { message: text };
      }
    }
    throw new Error(parsed?.error?.message || parsed?.errorMessage || parsed?.message || "GRE OTP activation failed.");
  }
  return text;
}

async function activateInactiveGreUser(loginName: string) {
  const { data } = await fetchGreJson(
    `/commons-iam-service/api/v1/obo/activate-inactive-user?tenantName=${encodeURIComponent(greMasterTenant)}&userName=${encodeURIComponent(loginName)}`,
  );
  return data;
}

async function reconcileGreUserMappings(users: Record<string, unknown>[]) {
  const nextUsers: Record<string, unknown>[] = [];
  for (const user of users) {
    const resolution = await resolveExistingGreUser(user);
    if (resolution.status === "mapped" && resolution.greUserId) {
      const patch = resolution.profile
        ? buildGreMappedPatch(user, resolution.profile as Record<string, unknown>)
        : {
          gre_user_id: resolution.greUserId,
          gre_login_name: resolution.greLoginName || null,
          gre_sync_status: "synced",
          gre_sync_message: requireString(user.gre_sync_message) || "GRE mapping is stored and ready for role sync.",
          gre_synced_at: new Date().toISOString(),
          gre_pending_role: null,
          gre_activation_mod_key: null,
          gre_activation_requested_at: null,
        };
      const needsUpdate =
        Number(user.gre_user_id || 0) !== Number(patch.gre_user_id || 0) ||
        requireString(user.gre_login_name) !== requireString(patch.gre_login_name) ||
        requireString(user.gre_sync_status) !== requireString(patch.gre_sync_status) ||
        (patch.email && requireString(user.email).toLowerCase() !== requireString(patch.email).toLowerCase()) ||
        (patch.phone && requireString(user.phone) !== requireString(patch.phone)) ||
        (patch.full_name && requireString(user.full_name) !== requireString(patch.full_name)) ||
        (patch.first_name && requireString(user.first_name) !== requireString(patch.first_name));
      if (needsUpdate) {
        const { error } = await adminClient.from("gre_mis_users").update({
          ...patch,
          updated_at: new Date().toISOString(),
        }).eq("id", requireString(user.id));
        if (error) throw new Error(error.message);
      }
        nextUsers.push({
          ...user,
          ...patch,
          __gre_roles: resolution.profile ? [...getGreRoleSetFromProfile(resolution.profile as Record<string, unknown>)].join(",") : "",
        });
        continue;
      }

    if (resolution.status !== requireString(user.gre_sync_status)) {
      await updateUserGreSyncFields(requireString(user.id), {
        gre_user_id: null,
        gre_login_name: resolution.greLoginName || null,
        gre_sync_status: resolution.status,
        gre_sync_message: resolution.message,
        gre_synced_at: null,
      });
    }
    nextUsers.push({
      ...user,
      gre_user_id: null,
      gre_login_name: resolution.greLoginName || null,
      gre_sync_status: resolution.status,
      gre_sync_message: resolution.message,
      gre_synced_at: null,
    });
  }
  return nextUsers;
}

async function addGreRole(greUserId: number, roleCode: string) {
  await callGreCtld(
    `/api/tenant/user/role/v3?roleCode=${encodeURIComponent(roleCode)}&userId=${encodeURIComponent(String(greUserId))}&returnIfExists=true&removeExistingRoles=false&removeExistingUserRoleHierarchy=false&reason=${encodeURIComponent("role hierarchy")}`,
    "POST",
    {},
  );
}

async function removeGreRole(greUserId: number, roleCode: string) {
  await callGreCtld(
    `/api/tenant/user/role/v1?roleCode=${encodeURIComponent(roleCode)}&userId=${encodeURIComponent(String(greUserId))}`,
    "DELETE",
  );
}

async function syncGreRoleAssignment(greUserId: number, targetRole: string) {
  const targetRoleCode = getRoleCodeForMisRole(targetRole);
  const rolesToRemove = [...new Set(["admin", "moderator", "curator", "user"]
    .filter((role) => role !== targetRole)
    .map((role) => getRoleCodeForMisRole(role)))];

  await addGreRole(greUserId, targetRoleCode);
  for (const roleCode of rolesToRemove) {
    try {
      await removeGreRole(greUserId, roleCode);
    } catch (error) {
      const message = error instanceof Error ? error.message : String(error);
      if (!/could not find user role|not found|user.*exists.*userrolemapid/i.test(message)) {
        throw error;
      }
    }
  }
}

async function removeGreTenantRoles(greUserId: number) {
  for (const roleCode of [...new Set(["admin", "moderator", "curator", "user"].map((role) => getRoleCodeForMisRole(role)))]) {
    try {
      await removeGreRole(greUserId, roleCode);
    } catch (error) {
      const message = error instanceof Error ? error.message : String(error);
      if (!/could not find user role|not found|user.*exists.*userrolemapid/i.test(message)) {
        throw error;
      }
    }
  }
}

function buildGreWorkforceDeactivationPayload(profile: Record<string, unknown>) {
  const userDTO = (profile.userDTO || {}) as Record<string, unknown>;
  const person = (userDTO.person || {}) as Record<string, unknown>;
  const personProfile = (person.personProfile || {}) as Record<string, unknown>;
  const personContacts = Array.isArray(person.personContacts) ? person.personContacts : [];
  const mobileContact = personContacts.find((entry) => {
    const contact = (entry?.contact || {}) as Record<string, unknown>;
    return requireString((contact.contactType || {})?.dataCode).toUpperCase() === "CONTACT_TYPE.MOBILE";
  }) as Record<string, unknown> | undefined;
  const mailContact = personContacts.find((entry) => {
    const contact = (entry?.contact || {}) as Record<string, unknown>;
    return requireString((contact.contactType || {})?.dataCode).toUpperCase() === "CONTACT_TYPE.MAIL";
  }) as Record<string, unknown> | undefined;

  return [
    {
      ...profile,
      functionName: "UPDATE",
      userDTO: {
        ...userDTO,
        isActive: false,
        person: {
          ...person,
          isActive: false,
          personProfile: {
            ...personProfile,
            isActive: false,
          },
        },
      },
      userAddressDTOList: [
        {
          primaryAddress: true,
          address: {
            line1: "Green Rural Economy",
            village: "NA",
            country: { id: 1 },
            state: { id: 1 },
            district: { id: 1 },
          },
        },
      ],
      userContactDTOList: [
        {
          primaryContact: true,
          contact: {
            contactType: { dataCode: "CONTACT_TYPE.MOBILE" },
            contactValue: requireString(((mobileContact?.contact || {}) as Record<string, unknown>).contactValue || userDTO.login),
          },
        },
        {
          primaryContact: false,
          contact: {
            contactType: { dataCode: "CONTACT_TYPE.MAIL" },
            contactValue: requireString(((mailContact?.contact || {}) as Record<string, unknown>).contactValue),
          },
        },
      ].filter((entry) => requireString((entry.contact as Record<string, unknown>).contactValue)),
    },
  ];
}

async function attemptDeactivateGreWorkforceUser(greUserId: number) {
  const response = await callGrePtld(`/api/workforce/userWrapper/v1?userId=${encodeURIComponent(String(greUserId))}`, "GET");
  const profile = (response.data || {}) as Record<string, unknown>;
  if (!Object.keys(profile).length) {
    throw new Error("GRE workforce profile could not be loaded for complete account removal.");
  }

  const payload = buildGreWorkforceDeactivationPayload(profile);
  try {
    await callGrePtld("/api/workforce/userWrapper/v1", "PUT", payload);
    return {
      ok: true,
      mode: "full_account",
      message: "GRE workforce account was marked inactive.",
    };
  } catch (error) {
    const message = error instanceof Error ? error.message : String(error);
    throw new Error(
      `GRE complete account removal is not yet fully verified for this tenant. The workforce deactivation attempt was rejected by GRE: ${message}`,
    );
  }
}

async function sendGreJson(path: string, method: string, payload: unknown, sessionId?: string) {
  const resolvedSessionId = sessionId || await loginToGre();
  const response = await fetch(`${greLoginBaseUrl}${path}`, {
    method,
    headers: {
      "x-sessionid": resolvedSessionId,
      "Content-Type": "application/json",
      Accept: "application/json, text/plain, */*",
      Origin: greSiteOrigin,
      Referer: `${greSiteOrigin}/`,
    },
    body: JSON.stringify(payload),
  });
  const text = await response.text().catch(() => "");
  let data: Record<string, unknown> | null = null;
  if (text) {
    try {
      data = JSON.parse(text);
    } catch {
      data = { message: text };
    }
  }
  if (!response.ok) {
    throw new Error(
      requireString(data?.error?.message || data?.errorMessage || data?.message || data?.successMessage) ||
      `GRE ${method} failed for ${path}.`,
    );
  }
  return data;
}

async function patchGreJson(path: string, payload: unknown, sessionId?: string) {
  return await sendGreJson(path, "PATCH", payload, sessionId);
}

async function updateGreRequestJson(path: string, payload: unknown, sessionId?: string) {
  try {
    return await sendGreJson(path, "PATCH", payload, sessionId);
  } catch (patchError) {
    const patchMessage = patchError instanceof Error ? patchError.message : String(patchError);
    try {
      return await sendGreJson(path, "PUT", payload, sessionId);
    } catch (putError) {
      const putMessage = putError instanceof Error ? putError.message : String(putError);
      throw new Error(`GRE request update failed. PATCH: ${patchMessage} PUT: ${putMessage}`);
    }
  }
}

async function getGreRefData(classCode: string) {
  if (greRefDataCache.has(classCode)) return greRefDataCache.get(classCode) || [];
  const { data } = await fetchGreJson(
    `/commons-request-management-service/api/v1/ref-data/class/${encodeURIComponent(classCode)}?direction=ASC&fetchContextDataOnly=false&languageCode=ENG&page=0&size=100`,
  );
  const elements = Array.isArray(data?.elements) ? data.elements : [];
  greRefDataCache.set(classCode, elements);
  return elements as Record<string, unknown>[];
}

function normalizeRichText(value: unknown) {
  const text = requireString(value);
  if (!text) return "<p></p>";
  if (/<[a-z][\s\S]*>/i.test(text)) return text;
  return `<p>${text.replace(/\n+/g, "<br/>")}</p>`;
}

function buildGreTextList(text: string) {
  return [{ id: 0, languageCode: "ENG", text: requireString(text) }];
}

function firstArrayObject(value: unknown) {
  return Array.isArray(value) && value.length && value[0] && typeof value[0] === "object"
    ? value[0] as Record<string, unknown>
    : null;
}

function normalizeGreLabel(value: unknown) {
  return normalizeComparable(value);
}

function extractGreEntityName(entity: Record<string, unknown> | null) {
  if (!entity) return "";
  const child = entity.child && typeof entity.child === "object" ? entity.child as Record<string, unknown> : null;
  if (child) {
    const childDirect = requireString(child.text || child.name || child.label || child.displayLabel);
    if (childDirect) return childDirect;
    const childNameEntry = firstArrayObject(child.name) || firstArrayObject(child.labels);
    const childLabel = requireString(childNameEntry?.text);
    if (childLabel) return childLabel;
  }
  const direct = requireString(entity.text || entity.name || entity.label || entity.displayLabel);
  if (direct) return direct;
  const nameEntry = firstArrayObject(entity.name) || firstArrayObject(entity.labels);
  return requireString(nameEntry?.text);
}

function extractGreRefDataCode(entity: Record<string, unknown> | null) {
  if (!entity) return "";
  const direct = requireString(entity.code);
  if (direct) return direct;
  const child = entity.child && typeof entity.child === "object" ? entity.child as Record<string, unknown> : null;
  return requireString(child?.code);
}

function buildGreSolutionAudienceValues(values: string[]) {
  return values.map((value, index) => ({
    id: 0,
    sequence: index,
    value: buildGreTextList(value),
  }));
}

function buildGreSpecificationEntry(
  template: Record<string, unknown>,
  value: string,
  specificationValues: unknown[] = [],
) {
  return {
    id: 0,
    sequence: parseNumber(template.sequence, 0),
    specificationMaster: parseNumber(template.id, 0),
    SpecificationMasterDTO: {
      id: parseNumber(template.id, 0),
      paramName: requireString(template.paramName),
      specificationCode: requireString(template.specificationCode),
      groupCode: requireString(template.groupCode),
      dataType: requireString(template.dataType),
      isMandatory: Boolean(template.isMandatory),
      isMultiValued: Boolean(template.isMultiValued),
      customRefClass: requireString(template.customRefClass) || undefined,
      value,
      specificationLabel: [],
      specificationDisplayLabel: [],
      classificationList: [],
      isActive: true,
      sequence: parseNumber(template.sequence, 0),
    },
    value,
    specificationValues,
  };
}

function extractGreResponseRecord(data: unknown) {
  if (Array.isArray(data)) return firstArrayObject(data);
  if (data && typeof data === "object") return data as Record<string, unknown>;
  return null;
}

function extractGreEntityRecord(data: unknown) {
  if (Array.isArray(data)) return firstArrayObject(data);
  if (!data || typeof data !== "object") return null;
  const record = data as Record<string, unknown>;
  for (const key of ["data", "elements", "content", "value", "result"]) {
    const nested = record[key];
    const nestedRecord = firstArrayObject(nested)
      || (nested && typeof nested === "object" && !Array.isArray(nested) ? nested as Record<string, unknown> : null);
    if (nestedRecord) return nestedRecord;
  }
  return record;
}

function extractGreEntityArray(data: unknown): Record<string, unknown>[] {
  if (Array.isArray(data)) {
    return data.filter((item) => item && typeof item === "object") as Record<string, unknown>[];
  }
  if (!data || typeof data !== "object") return [];
  const record = data as Record<string, unknown>;
  for (const key of ["elements", "data", "content", "value", "result"]) {
    const nested = extractGreEntityArray(record[key]);
    if (nested.length) return nested;
  }
  return [];
}

function normalizeGreLocationLabel(item: Record<string, unknown>) {
  const label = requireString(item.displayLabel || item.display_label || item.label || item.addressLabel || item.address_label);
  if (label) return label;
  const textValue = firstArrayObject(item.value);
  if (textValue?.text) return requireString(textValue.text);
  return [
    requireString(item.blockName || item.block_name || item.subDistrictName),
    requireString(item.districtName || item.district_name || item.cityName),
    requireString(item.stateName || item.state_name),
    requireString(item.countryName || item.country_name || "India"),
  ].filter(Boolean).join(", ");
}

function extractGreLocationCode(item: Record<string, unknown>) {
  const locationType = requireString(item.locationType || item.location_type || item.subType || item.sub_type).toUpperCase();
  if (locationType === "CITY") {
    return requireString(item.cityCode || item.city_code || item.code || item.locationCode || item.location_code);
  }
  if (locationType === "STATE") {
    return requireString(item.stateCode || item.state_code || item.code || item.locationCode || item.location_code);
  }
  if (locationType === "COUNTRY") {
    return requireString(item.countryCode || item.country_code || item.code || item.locationCode || item.location_code);
  }
  return requireString(item.code || item.locationCode || item.location_code || item.cityCode || item.stateCode || item.countryCode);
}

function extractGreLocationSubtype(item: Record<string, unknown>) {
  const locationType = requireString(item.locationType || item.location_type);
  if (locationType) return locationType.toUpperCase();
  return requireString(item.subType || item.sub_type || item.locationKind || item.location_kind || item.type).toUpperCase();
}

const indianStateLabels = new Set([
  "andhra pradesh",
  "arunachal pradesh",
  "assam",
  "bihar",
  "chhattisgarh",
  "goa",
  "gujarat",
  "haryana",
  "himachal pradesh",
  "jharkhand",
  "karnataka",
  "kerala",
  "madhya pradesh",
  "maharashtra",
  "manipur",
  "meghalaya",
  "mizoram",
  "nagaland",
  "odisha",
  "orissa",
  "punjab",
  "rajasthan",
  "sikkim",
  "tamil nadu",
  "telangana",
  "tripura",
  "uttar pradesh",
  "uttarakhand",
  "west bengal",
  "andaman and nicobar islands",
  "chandigarh",
  "dadra and nagar haveli and daman and diu",
  "delhi",
  "jammu and kashmir",
  "ladakh",
  "lakshadweep",
  "puducherry",
]);

function splitLocationParts(value: unknown) {
  return requireString(value)
    .split(",")
    .map((part) => part.trim())
    .filter(Boolean)
    .filter((part) => normalizeComparable(part) !== "india");
}

function isIndiaLocationCandidate(item: Record<string, unknown>, queryParts: string[]) {
  const label = normalizeComparable(normalizeGreLocationLabel(item));
  const country = normalizeComparable(item.countryName || item.country_name || item.country || item.countryLabel);
  const state = normalizeComparable(item.stateName || item.state_name || item.state || item.stateLabel);
  if (country === "india" || label.includes(" india")) return true;
  if (state && indianStateLabels.has(state)) return true;
  return queryParts.some((part) => indianStateLabels.has(normalizeComparable(part)));
}

function greLocationCandidateScore(item: Record<string, unknown>, query: string) {
  const queryParts = splitLocationParts(query);
  const normalizedQuery = normalizeComparable(query);
  const normalizedParts = queryParts.map((part) => normalizeComparable(part)).filter(Boolean);
  const label = normalizeComparable(normalizeGreLocationLabel(item));
  if (!label || !normalizedQuery) return -1;

  const queryMentionsIndia = normalizedParts.some((part) => indianStateLabels.has(part)) || /\bindia\b/i.test(requireString(query));
  const indiaCandidate = isIndiaLocationCandidate(item, queryParts);
  if (queryMentionsIndia && !indiaCandidate) return -1;

  let score = indiaCandidate ? 120 : 0;
  if (label === normalizedQuery) score += 600;
  if (label.startsWith(`${normalizedQuery} `) || label.startsWith(normalizedQuery)) score += 420;
  if (normalizedParts.length && normalizedParts.every((part) => label.includes(part))) score += 300;
  if (normalizedParts[0] && label.startsWith(normalizedParts[0])) score += 180;

  const subtype = extractGreLocationSubtype(item);
  const stateOnlyQuery = normalizedParts.length === 1 && indianStateLabels.has(normalizedParts[0]);
  if (stateOnlyQuery) {
    if (subtype === "STATE") score += 1200;
    if (["CITY", "DISTRICT", "BLOCK", "SUB_DISTRICT", "SUBDISTRICT", "TEHSIL"].includes(subtype)) score -= 250;
  }
  if (normalizedParts.length >= 3 && ["BLOCK", "SUB_DISTRICT", "SUBDISTRICT", "TEHSIL", "CITY", "DISTRICT"].includes(subtype)) score += 90;
  if (normalizedParts.length === 2 && ["DISTRICT", "CITY"].includes(subtype)) score += 70;
  if (normalizedParts.length === 1 && ["STATE", "COUNTRY"].includes(subtype)) score += 60;

  const state = normalizeComparable(item.stateName || item.state_name || item.state || item.stateLabel);
  const district = normalizeComparable(item.districtName || item.district_name || item.cityName || item.city_name || item.district || item.city);
  const block = normalizeComparable(item.blockName || item.block_name || item.subDistrictName || item.sub_district_name || item.block);
  if (state && normalizedParts.includes(state)) score += 100;
  if (district && normalizedParts.includes(district)) score += 120;
  if (block && normalizedParts.includes(block)) score += 140;

  return score;
}

function buildGreLocationSearchQueries(query: string) {
  const parts = splitLocationParts(query);
  const queries = [
    query,
    ...parts,
    parts.slice(0, 2).join(", "),
    parts.slice(-2).join(", "),
  ];
  return uniqueStrings(queries.map((item) => requireString(item)).filter(Boolean));
}

function toGreLocationCodeTail(value: string) {
  return requireString(value)
    .toUpperCase()
    .replace(/[^A-Z0-9]+/g, "_")
    .replace(/^_+|_+$/g, "");
}

function titleCaseLocation(value: string) {
  return requireString(value)
    .toLowerCase()
    .replace(/\b\w/g, (character) => character.toUpperCase());
}

function buildDirectGreLocationValue(query: string) {
  const parts = splitLocationParts(query);
  if (!parts.length && normalizeComparable(query) === "india") {
    return {
      code: "REGION_COUNTRY.INDIA",
      id: 0,
      subType: "COUNTRY",
      type: "LOCATION",
      value: buildGreTextList("India"),
    };
  }
  if (parts.length === 1 && indianStateLabels.has(normalizeComparable(parts[0]))) {
    const label = titleCaseLocation(parts[0]);
    return {
      code: `REGION_STATE.${toGreLocationCodeTail(parts[0])}`,
      id: 0,
      subType: "STATE",
      type: "LOCATION",
      value: buildGreTextList(`${label}, India`),
    };
  }
  return null;
}

function extractGreTagEntry(entity: Record<string, unknown> | null, sequence: number) {
  if (!entity) return null;
  const tagCode = requireString(entity.tagCode || entity.tagIdentifier);
  const tagId = parseNumber(entity.tagId, 0);
  if (!tagCode || !tagId) return null;
  return {
    id: 0,
    tagCode,
    tagId,
    tagSequence: sequence,
    isActive: true,
  };
}

async function fetchGreTagsByCodes(tagCodes: string[], sessionId: string) {
  const uniqueCodes = uniqueStrings(tagCodes.map((item) => requireString(item)).filter(Boolean));
  if (!uniqueCodes.length) return [];
  const query = uniqueCodes.join(",");
  const { data } = await requestGreGatewayJson(
    `/commons-domain-service/api/v1/tag/codes?codes=${encodeURIComponent(query)}`,
    "GET",
    undefined,
    sessionId,
  );
  if (Array.isArray(data)) return data as Record<string, unknown>[];
  if (Array.isArray((data as Record<string, unknown>)?.value)) {
    return (data as Record<string, unknown>).value as Record<string, unknown>[];
  }
  if (Array.isArray((data as Record<string, unknown>)?.data)) {
    return (data as Record<string, unknown>).data as Record<string, unknown>[];
  }
  if (data && typeof data === "object") {
    return [data as Record<string, unknown>];
  }
  return [];
}

async function buildGreTagEntriesFromCodes(tagCodes: string[], sessionId: string) {
  const tags = await fetchGreTagsByCodes(tagCodes, sessionId);
  return uniqueStrings(tagCodes).map((tagCode, index) => {
    const matched = tags.find((item) =>
      requireString(item.code || item.tagCode || item.identifier) === tagCode
    );
    if (!matched) return null;
    const tagId = parseNumber(matched.id || matched.tagId, 0);
    if (!tagId) return null;
    return {
      id: 0,
      tagCode,
      tagId,
      tagSequence: index,
      isActive: true,
    };
  }).filter(Boolean) as Record<string, unknown>[];
}

function buildGreFallbackVariety(applicationId: string, applicationName: string) {
  return {
    id: parseNumber(applicationId, 0),
    varietyCode: `GRE_MIS.${applicationId || "VARIETY"}`,
    name: buildGreTextList(applicationName || "Application"),
    description: buildGreTextList(""),
    tagIdentifier: "",
  };
}

function buildGreTagIdentifierFromCode(code: string) {
  const normalized = requireString(code);
  return normalized ? `TAG.${normalized}` : "";
}

function buildGreVarietyTagIdentifier(genericProductCode: string, applicationName: string) {
  const base = requireString(genericProductCode);
  const suffix = requireString(applicationName)
    .toUpperCase()
    .replace(/[^A-Z0-9]+/g, "_")
    .replace(/^_+|_+$/g, "");
  return base && suffix ? `TAG.${base}.${suffix}` : "";
}

function buildGreNameMl(text: string) {
  return buildGreTextList(text);
}

function prettifyGreCodeTail(code: string) {
  return requireString(code)
    .split(".")
    .pop()
    ?.replace(/_/g, " ")
    .toLowerCase()
    .replace(/\b\w/g, (character) => character.toUpperCase()) || "";
}

function buildGreClassificationStub(tagMeta: Record<string, unknown> | null) {
  if (!tagMeta) return [];
  const subCategoryCode = requireString(tagMeta.subCategoryCode);
  const context = requireString(tagMeta.context) || "COMMONS.GRE";
  if (!subCategoryCode) return [];
  return [
    {
      id: 241,
      code: subCategoryCode,
      context,
      name: buildGreNameMl(prettifyGreCodeTail(subCategoryCode)),
      description: [],
      productType: "VALUE_CHAIN",
      iconPic: "",
      logoURL: "",
    },
  ];
}

async function resolveGreHierarchyMatch(
  primaryValuechain: string,
  primaryApplication: string,
) {
  const normalizedValuechain = normalizeComparable(primaryValuechain);
  const normalizedApplication = normalizeComparable(primaryApplication);
  if (!normalizedValuechain) throw new Error("Primary Value Chain is required.");
  if (!normalizedApplication) throw new Error("Primary Application is required.");

  const { data, error } = await adminClient
    .from("offerings")
    .select("primary_valuechain_id, primary_valuechain, primary_application_id, primary_application")
    .ilike("primary_valuechain", `%${primaryValuechain}%`)
    .limit(500);
  if (error) throw new Error(error.message);

  const rows = Array.isArray(data) ? data as Record<string, unknown>[] : [];
  const exactApplication = rows.find((row) =>
    normalizeComparable(row.primary_valuechain) === normalizedValuechain &&
    normalizeComparable(row.primary_application) === normalizedApplication &&
    requireString(row.primary_valuechain_id) &&
    requireString(row.primary_application_id)
  );
  if (exactApplication) return exactApplication;

  const exactValuechain = rows.find((row) =>
    normalizeComparable(row.primary_valuechain) === normalizedValuechain &&
    requireString(row.primary_valuechain_id)
  );
  if (exactValuechain && normalizedApplication === normalizeComparable(exactValuechain.primary_application)) return exactValuechain;

  throw new Error(`Could not map GRE hierarchy for "${primaryValuechain}" -> "${primaryApplication}".`);
}

function inferGreHierarchyFromLocalSignals(payload: Record<string, unknown>) {
  const signalText = [
    requireString(payload.offering_name),
    requireString(payload.solution_name),
    requireString(payload.about_offering_text),
    requireString(payload.about_solution_text),
    ...asStringArray(payload.tags),
  ].join(" ").toLowerCase();

  if (/\b(goat|buck|doe|kid|goatery|livestock)\b/.test(signalText)) {
    return { primary_valuechain: "Livestock", primary_application: "Goat" };
  }

  return null;
}

async function fetchGreGenericProductDetail(genericProductId: string, sessionId: string) {
  const { data: detailData } = await requestGreGatewayJson(
    `/commons-product-service/api/v1/generic-product/detail?genericProductIds=${encodeURIComponent(genericProductId)}`,
    "GET",
    undefined,
    sessionId,
  );
  const detailRecord = extractGreEntityRecord(detailData);
  let record = detailRecord;
  try {
    const { data: typeData } = await requestGreGatewayJson(
      `/commons-product-service/api/v1/generic-product/type?marketId=${encodeURIComponent(greMarketId)}&page=0&size=500&types=VALUE_CHAIN`,
      "GET",
      undefined,
      sessionId,
    );
    const richRecord = extractGreEntityArray(typeData).find((item) =>
      String(item.id || item.genericProductId) === String(genericProductId)
    );
    if (richRecord?.id) record = richRecord;
  } catch {
    // The detail endpoint remains the supported fallback for older GRE tenants.
  }
  if (!record) throw new Error(`GRE generic product detail was not found for id ${genericProductId}.`);
  return record;
}

function normalizeGreGenericProductReference(
  source: Record<string, unknown>,
  genericProductId: string,
  fallbackName = "",
) {
  const id = parseNumber(source.id || source.genericProductId || genericProductId, 0);
  if (!id) throw new Error("The selected GRE value chain does not have a persisted generic product ID.");
  const code = requireString(source.code || source.genericProductCode);
  const sourceName = Array.isArray(source.name)
    ? source.name
    : Array.isArray(source.genericProductName)
      ? source.genericProductName
      : buildGreTextList(fallbackName || prettifyGreCodeTail(code));
  const sourceDescription = Array.isArray(source.description)
    ? source.description
    : Array.isArray(source.genericProductDescription)
      ? source.genericProductDescription
      : [];
  return {
    id,
    ...(requireString(source.uuid) ? { uuid: source.uuid } : {}),
    code,
    name: sourceName,
    description: sourceDescription,
    tagIdentifier: requireString(source.tagIdentifier) || buildGreTagIdentifierFromCode(code),
    type: requireString(source.type) || "VALUE_CHAIN",
    ...(requireString(source.productClass) ? { productClass: source.productClass } : {}),
    marketId: parseNumber(source.marketId, 0) || parseNumber(greMarketId, 0),
    isPrivate: Boolean(source.isPrivate),
    classificationList: Array.isArray(source.classificationList) ? source.classificationList : [],
    genericProductVarietyList: Array.isArray(source.genericProductVarietyList) ? source.genericProductVarietyList : [],
  };
}

function normalizeGreVarietyReference(
  source: Record<string, unknown> | null,
  applicationId: string,
  applicationName: string,
  genericProductCode: string,
) {
  const id = parseNumber(source?.id || source?.genericProductVarietyId || applicationId, 0);
  if (!id) return null;
  const name = Array.isArray(source?.name)
    ? source?.name
    : Array.isArray(source?.genericProductVarietyName)
      ? source?.genericProductVarietyName
      : buildGreTextList(applicationName || "Application");
  const tagIdentifier = requireString(source?.tagIdentifier)
    || buildGreVarietyTagIdentifier(genericProductCode, applicationName);
  return {
    id,
    ...(requireString(source?.uuid) ? { uuid: source?.uuid } : {}),
    varietyCode: requireString(source?.varietyCode || source?.code)
      || tagIdentifier.replace(/^TAG\./, "")
      || `GRE_MIS.${id}`,
    name,
    description: Array.isArray(source?.description) ? source?.description : [],
    tagIdentifier,
  };
}

async function fetchGreGenericProductApplications(genericProductId: string, sessionId: string) {
  const { data } = await requestGreGatewayJson(
    `/commons-product-service/api/v1/generic-product-variety/page?genericProductId=${encodeURIComponent(genericProductId)}&marketId=${encodeURIComponent(greMarketId)}&page=0&size=200`,
    "GET",
    undefined,
    sessionId,
  );
  return extractGreEntityArray(data);
}

async function resolveLocalGreHierarchyLabels(genericProductId: string, applicationId: string) {
  if (!genericProductId) return { valueChain: "", application: "" };
  let query = adminClient
    .from("offerings")
    .select("primary_valuechain,primary_application")
    .eq("primary_valuechain_id", genericProductId);
  if (applicationId) query = query.eq("primary_application_id", applicationId);
  const { data } = await query.not("primary_valuechain", "is", null).limit(1).maybeSingle();
  return {
    valueChain: requireString(data?.primary_valuechain),
    application: requireString(data?.primary_application),
  };
}

async function fetchGreTraderList(sessionId: string): Promise<Record<string, unknown>[]> {
  const { data } = await requestGreGatewayJson(
    `/commons-market-service/api/v1/trader-center-product/trader-list?traderDisplayName=&marketId=${encodeURIComponent(greMarketId)}&traderStatus=DEFAULT`,
    "GET",
    undefined,
    sessionId,
  );
  if (Array.isArray(data)) return data as Record<string, unknown>[];
  if (Array.isArray((data as Record<string, unknown>)?.elements)) {
    return (data as Record<string, unknown>).elements as Record<string, unknown>[];
  }
  return [];
}

function resolveGreVarietyFromProductDetail(
  genericProduct: Record<string, unknown>,
  applicationId: string,
  applicationName: string,
) {
  const varieties = Array.isArray(genericProduct.genericProductVarietyList)
    ? genericProduct.genericProductVarietyList as Record<string, unknown>[]
    : [];
  const normalizedApplicationName = normalizeComparable(applicationName);
  return varieties.find((item) =>
    String(item.id ?? "") === applicationId ||
    normalizeGreLabel(extractGreEntityName(item)) === normalizedApplicationName
  ) || null;
}

async function resolveGreSolutionHierarchy(payload: Record<string, unknown>, sessionId: string) {
  const primaryValuechain = requireString(payload.primary_valuechain);
  const primaryApplication = requireString(payload.primary_application);
  const secondaryValuechain = requireString(payload.secondary_valuechain);
  const secondaryApplication = requireString(payload.secondary_application);

  const primaryMatch = await resolveGreHierarchyMatch(primaryValuechain, primaryApplication);
  const genericProductId = requireString(primaryMatch.primary_valuechain_id);
  const primaryApplicationId = requireString(primaryMatch.primary_application_id);
  const genericProduct = await fetchGreGenericProductDetail(genericProductId, sessionId);
  const primaryTagCode = buildGreTagIdentifierFromCode(requireString(genericProduct.genericProductCode || genericProduct.code));
  const primaryVarietyTagCode = buildGreVarietyTagIdentifier(
    requireString(genericProduct.genericProductCode || genericProduct.code),
    primaryApplication,
  );
  const primaryTagRecords = await fetchGreTagsByCodes(
    [primaryTagCode, primaryVarietyTagCode].filter(Boolean),
    sessionId,
  );
  const primaryProductTag = primaryTagRecords.find((item) => requireString(item.code) === primaryTagCode) || null;
  const primaryVarietyTag = primaryTagRecords.find((item) => requireString(item.code) === primaryVarietyTagCode) || null;
  if (!requireString(genericProduct.id)) {
    genericProduct.id = parseNumber(genericProduct.genericProductId, 0) || parseNumber(genericProductId, 0);
  }
  if (!requireString(genericProduct.tagIdentifier) && requireString(genericProduct.genericProductCode || genericProduct.code)) {
    genericProduct.tagIdentifier = buildGreTagIdentifierFromCode(requireString(genericProduct.genericProductCode || genericProduct.code));
  }
  if (!requireString(genericProduct.code) && requireString(genericProduct.genericProductCode)) {
    genericProduct.code = requireString(genericProduct.genericProductCode);
  }
  if (!Array.isArray(genericProduct.name) && Array.isArray(genericProduct.genericProductName)) {
    genericProduct.name = genericProduct.genericProductName;
  }
  if (!Array.isArray(genericProduct.name)) {
    genericProduct.name = buildGreNameMl(primaryValuechain);
  }
  if (!Array.isArray(genericProduct.description)) {
    genericProduct.description = Array.isArray(genericProduct.genericProductDescription) ? genericProduct.genericProductDescription : [];
  }
  if (!Array.isArray(genericProduct.classificationList) || !genericProduct.classificationList.length) {
    genericProduct.classificationList = buildGreClassificationStub(primaryProductTag);
  }
  if (genericProduct.marketId === undefined) genericProduct.marketId = parseNumber(greMarketId, 0);
  if (genericProduct.isPrivate === undefined) genericProduct.isPrivate = false;
  if (!requireString(genericProduct.type)) genericProduct.type = "VALUE_CHAIN";
  const primaryApplications = await fetchGreGenericProductApplications(genericProductId, sessionId);
  const genericProductVariety = resolveGreVarietyFromProductDetail(genericProduct, primaryApplicationId, primaryApplication)
    || primaryApplications.find((item) =>
      String(item.id ?? "") === primaryApplicationId ||
      normalizeGreLabel(extractGreEntityName(item)) === normalizeComparable(primaryApplication)
    );
  const resolvedPrimaryVariety = genericProductVariety || buildGreFallbackVariety(primaryApplicationId, primaryApplication);
  if (!requireString(resolvedPrimaryVariety.id)) {
    resolvedPrimaryVariety.id = parseNumber(primaryApplicationId, 0);
  }
  if (!requireString(resolvedPrimaryVariety.tagIdentifier)) {
    resolvedPrimaryVariety.tagIdentifier = buildGreVarietyTagIdentifier(
      requireString(genericProduct.code || genericProduct.genericProductCode),
      primaryApplication,
    );
  }
  if (!requireString(resolvedPrimaryVariety.varietyCode)) {
    resolvedPrimaryVariety.varietyCode = requireString(resolvedPrimaryVariety.tagIdentifier).replace(/^TAG\./, "") || `GRE_MIS.${primaryApplicationId}`;
  }
  if (!Array.isArray(resolvedPrimaryVariety.name)) {
    resolvedPrimaryVariety.name = buildGreNameMl(primaryApplication);
  }
  if (!Array.isArray(resolvedPrimaryVariety.description)) {
    resolvedPrimaryVariety.description = [];
  }
  if (!Array.isArray(genericProduct.genericProductVarietyList) || !genericProduct.genericProductVarietyList.length) {
    genericProduct.genericProductVarietyList = [resolvedPrimaryVariety];
  }

  const tagCodes = [
    requireString(genericProduct.tagIdentifier),
    requireString(resolvedPrimaryVariety?.tagIdentifier),
  ].filter(Boolean);

  if (secondaryValuechain && secondaryApplication) {
    try {
      const secondaryMatch = await resolveGreHierarchyMatch(secondaryValuechain, secondaryApplication);
      const secondaryGenericProduct = await fetchGreGenericProductDetail(requireString(secondaryMatch.primary_valuechain_id), sessionId);
      const secondaryTagCode = buildGreTagIdentifierFromCode(requireString(secondaryGenericProduct.genericProductCode || secondaryGenericProduct.code));
      const secondaryVarietyTagCode = buildGreVarietyTagIdentifier(
        requireString(secondaryGenericProduct.genericProductCode || secondaryGenericProduct.code),
        secondaryApplication,
      );
      if (!requireString(secondaryGenericProduct.tagIdentifier) && requireString(secondaryGenericProduct.genericProductCode || secondaryGenericProduct.code)) {
        secondaryGenericProduct.tagIdentifier = buildGreTagIdentifierFromCode(requireString(secondaryGenericProduct.genericProductCode || secondaryGenericProduct.code));
      }
      if (!requireString(secondaryGenericProduct.id)) {
        secondaryGenericProduct.id = parseNumber(secondaryGenericProduct.genericProductId, 0) || parseNumber(secondaryMatch.primary_valuechain_id, 0);
      }
      if (!requireString(secondaryGenericProduct.code) && requireString(secondaryGenericProduct.genericProductCode)) {
        secondaryGenericProduct.code = requireString(secondaryGenericProduct.genericProductCode);
      }
      if (!Array.isArray(secondaryGenericProduct.name) && Array.isArray(secondaryGenericProduct.genericProductName)) {
        secondaryGenericProduct.name = secondaryGenericProduct.genericProductName;
      }
      if (!Array.isArray(secondaryGenericProduct.name)) {
        secondaryGenericProduct.name = buildGreNameMl(secondaryValuechain);
      }
      if (!Array.isArray(secondaryGenericProduct.description)) {
        secondaryGenericProduct.description = Array.isArray(secondaryGenericProduct.genericProductDescription) ? secondaryGenericProduct.genericProductDescription : [];
      }
      if (secondaryGenericProduct.marketId === undefined) secondaryGenericProduct.marketId = parseNumber(greMarketId, 0);
      if (secondaryGenericProduct.isPrivate === undefined) secondaryGenericProduct.isPrivate = false;
      if (!requireString(secondaryGenericProduct.type)) secondaryGenericProduct.type = "VALUE_CHAIN";
      const secondaryTagRecords = await fetchGreTagsByCodes(
        [secondaryTagCode, secondaryVarietyTagCode].filter(Boolean),
        sessionId,
      );
      const secondaryProductTag = secondaryTagRecords.find((item) => requireString(item.code) === secondaryTagCode) || null;
      if (!Array.isArray(secondaryGenericProduct.classificationList) || !secondaryGenericProduct.classificationList.length) {
        secondaryGenericProduct.classificationList = buildGreClassificationStub(secondaryProductTag);
      }
      const secondaryApplications = await fetchGreGenericProductApplications(requireString(secondaryMatch.primary_valuechain_id), sessionId);
      const secondaryVariety = resolveGreVarietyFromProductDetail(
        secondaryGenericProduct,
        requireString(secondaryMatch.primary_application_id),
        secondaryApplication,
      ) || secondaryApplications.find((item) =>
        String(item.id ?? "") === requireString(secondaryMatch.primary_application_id) ||
        normalizeGreLabel(extractGreEntityName(item)) === normalizeComparable(secondaryApplication)
      ) || null;
      if (secondaryVariety && !requireString(secondaryVariety.tagIdentifier)) {
        secondaryVariety.tagIdentifier = buildGreVarietyTagIdentifier(
          requireString(secondaryGenericProduct.code || secondaryGenericProduct.genericProductCode),
          secondaryApplication,
        );
      }
      if (secondaryVariety) {
        if (!requireString(secondaryVariety.id)) secondaryVariety.id = parseNumber(secondaryMatch.primary_application_id, 0);
        if (!requireString(secondaryVariety.varietyCode)) {
          secondaryVariety.varietyCode = requireString(secondaryVariety.tagIdentifier).replace(/^TAG\./, "") || `GRE_MIS.${requireString(secondaryMatch.primary_application_id)}`;
        }
        if (!Array.isArray(secondaryVariety.name)) secondaryVariety.name = buildGreNameMl(secondaryApplication);
        if (!Array.isArray(secondaryVariety.description)) secondaryVariety.description = [];
      }
      [secondaryGenericProduct, secondaryVariety].forEach((entry) => {
        const code = requireString(entry?.tagIdentifier);
        if (code) tagCodes.push(code);
      });
    } catch {
      // Secondary hierarchy is optional for write-back.
    }
  }

  const solutionTagList = await buildGreTagEntriesFromCodes(tagCodes, sessionId);

  return {
    genericProductId,
    primaryApplicationId,
    genericProduct,
    genericProductVariety: resolvedPrimaryVariety,
    solutionTagList,
  };
}

async function resolveGreOfferingTypeAndSubType(payload: Record<string, unknown>, sessionId: string) {
  const offeringCategory = requireString(payload.offering_category).toLowerCase();
  let offeringGroupCode: string;
  if (offeringCategory === "service offerings") {
    offeringGroupCode = "OFFERINGS.SERVICE_OFFERINGS";
  } else if (offeringCategory === "product offerings") {
    offeringGroupCode = "OFFERINGS.PRODUCT_OFFERINGS";
  } else if (offeringCategory === "knowledge offerings") {
    offeringGroupCode = "OFFERINGS.KNOWLEDGE_OFFERINGS";
  } else {
    throw new Error(`GRE write-back is not implemented for category: ${offeringCategory}`);
  }
  const subTypes = await fetchGreProductRefHierarchy(offeringGroupCode, sessionId);
  let target = requireString(payload.offering_type);
  // Default empty offering_type based on category
  if (!target) {
    const categoryDefaults: Record<string, string> = {
      "service offerings": "Training",
      "knowledge offerings": "SOP Manuals",
    };
    target = categoryDefaults[offeringCategory] || "";
  }
  if (!target && offeringCategory === "product offerings") {
    throw new Error("Product offering type is required for GRE sync. Select Machinery, Plant Setup, Product/Raw Material Bought, or Raw Material Supply.");
  }
  const normalizedTarget = normalizeComparable(target);
  const aliases = greOfferingTypeAliases[normalizedTarget] || [];
  const matched = findGreRefDataOption(subTypes, target, [
    ...aliases,
    target.replace(/\//g, " "),
    target.replace(/\s*&\s*/g, " "),
    target.replace(/\s+/g, " "),
  ]);
  if (!matched) {
    const fallbackCode = greServiceOfferingSubtypeFallbacks[normalizedTarget];
    if (fallbackCode && offeringCategory === "service offerings") {
      return {
        offeringGroupCode,
        offeringSubTypeCode: fallbackCode,
      };
    }
    if (offeringCategory === "product offerings") {
      throw new Error(`Could not map GRE product offering type for "${target}". Please select a valid Product type from GramEEE before upload.`);
    }
    // Fall back to a default subtype based on HAR captures
    const defaultSubTypes: Record<string, string> = {
      "service offerings": "OFFERINGS_CATEGORY.TRAINING",
      "knowledge offerings": "OFFERINGS_CATEGORY.SOP_MANUALS",
    };
    const fallback = defaultSubTypes[offeringCategory];
    if (fallback) {
      return { offeringGroupCode, offeringSubTypeCode: fallback };
    }
    throw new Error(`Could not map GRE offering type for "${target}" in ${offeringCategory}.`);
  }
  return {
    offeringGroupCode,
    offeringSubTypeCode: extractGreRefDataCode(matched),
  };
}

async function resolveGreChipValues(
  classCode: string,
  labels: string[],
  sessionId: string,
  aliasMap: Record<string, string[]> = {},
) {
  const options = await fetchGreProductRefData(classCode, sessionId);
  return labels.map((label, index) => {
    const normalizedLabel = normalizeComparable(label);
    const fallbackCode = classCode === "CLASS.TRAINING_LANGUAGE"
      ? greTrainingLanguageFallbacks[normalizedLabel]
      : "";
    let matched = findGreRefDataOption(options, label, aliasMap[label] || aliasMap[normalizedLabel] || []);
    if (!matched && fallbackCode) {
      matched = options.find((option) => requireString(option.code) === fallbackCode) || null;
    }
    if (!matched && fallbackCode) {
      return {
        code: fallbackCode,
        id: 0,
        sequence: index,
      };
    }
    if (!matched) throw new Error(`Could not map GRE option "${label}" for ${classCode}.`);
    return {
      code: requireString(matched.code),
      id: 0,
      sequence: index,
    };
  });
}

async function resolveGreLocationValues(geographies: string[], sessionId: string) {
  const resolved: Record<string, unknown>[] = [];
  for (const geography of geographies) {
    const query = requireString(geography);
    if (!query) continue;
    const directLocation = buildDirectGreLocationValue(query);
    if (directLocation) {
      resolved.push(directLocation);
      continue;
    }
    const candidateMap = new Map<string, Record<string, unknown>>();
    for (const searchQuery of buildGreLocationSearchQueries(query)) {
      const { data } = await requestGreGatewayJson(
        `/commons-search-service/api/v1/commons-location/search?keyword=${encodeURIComponent(searchQuery)}&page=0&size=25&cityData=true`,
        "GET",
        undefined,
        sessionId,
      );
      const elements = Array.isArray((data as Record<string, unknown>)?.elements)
        ? ((data as Record<string, unknown>).elements as Record<string, unknown>[])
        : Array.isArray(data)
          ? data as Record<string, unknown>[]
          : [];
      elements.forEach((item) => {
        const key = [
          extractGreLocationCode(item),
          extractGreLocationSubtype(item),
          normalizeGreLocationLabel(item),
        ].map((part) => requireString(part)).join("|");
        if (key && !candidateMap.has(key)) candidateMap.set(key, item);
      });
    }
    const candidates = [...candidateMap.values()]
      .map((item) => ({ item, score: greLocationCandidateScore(item, query) }))
      .filter((entry) => entry.score >= 0)
      .sort((left, right) => right.score - left.score);
    const match = candidates[0]?.item || null;
    if (!match) throw new Error(`Could not map GRE geography for "${query}".`);
    const code = extractGreLocationCode(match);
    const subType = extractGreLocationSubtype(match) || "DISTRICT";
    const label = normalizeGreLocationLabel(match) || query;
    if (!code) throw new Error(`GRE geography code is missing for "${query}".`);
    resolved.push({
      code,
      id: 0,
      subType,
      type: "LOCATION",
      value: buildGreTextList(label),
    });
  }
  return resolved;
}

function buildGreSolutionCreatePayload(
  payload: Record<string, unknown>,
  hierarchy: {
    genericProduct: Record<string, unknown>;
    genericProductVariety?: Record<string, unknown> | null;
    solutionTagList: Record<string, unknown>[];
  },
  traderId: string,
) {
  const title = requireString(payload.solution_name);
  const description = requireString(payload.about_solution_html || payload.about_solution_text);
  const audience = asStringArray(payload.solution_audience);
  if (!title) throw new Error("Solution Name is required.");
  if (!description) throw new Error("Solution Description is required.");
  if (!audience.length) throw new Error("At least one 'Who Can avail it' choice is required.");

  const solutionDTO: Record<string, unknown> = {
    id: 0,
    title: buildGreTextList(title),
    description: buildGreTextList(description),
    isGenericSolution: false,
    statusUpdatedOnDate: Date.now(),
    genericProduct: hierarchy.genericProduct,
    solutionTagList: hierarchy.solutionTagList,
    marketId: greMarketId,
    solutionSpecificationList: [
      {
        id: 0,
        sequence: 1,
        specificationMaster: {
          id: 71,
          paramName: "Who Can avail it?",
          specificationCode: "SOLUTION_WHO_CAN_AVAIL",
          customRefClass: "CLASS.COMMUNITY_ENTITIES",
          groupCode: "SPECIFICATION_GROUP.SOLUTION",
          dataType: "CHIP",
          isMandatory: true,
          isMultiValued: true,
          specificationLabel: [],
          specificationDisplayLabel: [],
          classificationList: [],
          isActive: true,
          sequence: 1,
        },
        specificationValues: buildGreSolutionAudienceValues(audience),
      },
    ],
    status: "SOLUTION_STATUS.DRAFT",
    solutionClass: "SOLUTION_CLASS.VALUE_CHAIN",
  };
  if (hierarchy.genericProductVariety) {
    solutionDTO.genericProductVariety = hierarchy.genericProductVariety;
  }
  return {
    channelId: greChannelId,
    marketId: greMarketId,
    traderId: Number(traderId),
    status: "TRADER_CENTER_SOLUTION_STATUS.DRAFT",
    solutionDTO,
  };
}

function validateGreSolutionCreateReferences(payload: Record<string, unknown>, requireVariety = false) {
  const solution = payload.solutionDTO as Record<string, unknown> | undefined;
  const genericProduct = solution?.genericProduct as Record<string, unknown> | undefined;
  const genericProductVariety = solution?.genericProductVariety as Record<string, unknown> | undefined;
  const genericProductId = parseNumber(genericProduct?.id, 0);
  const genericProductVarietyId = parseNumber(genericProductVariety?.id, 0);
  if (!genericProductId) {
    throw new Error("GRE preflight blocked the upload because the selected value chain has no persisted genericProduct.id.");
  }
  if (requireVariety && !genericProductVarietyId) {
    throw new Error("GRE preflight blocked the upload because the selected application has no persisted genericProductVariety.id.");
  }
  return { genericProductId, genericProductVarietyId };
}

function buildGreApprovalPayload(
  currentSolution: unknown,
  traderId: string,
  solutionId: number,
) {
  const currentRecord = extractGreEntityRecord(currentSolution);
  if (!currentRecord) throw new Error("GRE approval preflight could not read the pending solution.");
  const solutionDTO: Record<string, unknown> = {};
  for (const key of [
    "title",
    "description",
    "isGenericSolution",
    "statusUpdatedOnDate",
    "genericProduct",
    "genericProductVariety",
    "solutionTagList",
    "marketId",
    "solutionSpecificationList",
    "solutionClass",
  ]) {
    if (currentRecord[key] !== undefined) solutionDTO[key] = currentRecord[key];
  }
  solutionDTO.id = solutionId;
  solutionDTO.status = "SOLUTION_STATUS.PUBLISHED";
  validateGreSolutionCreateReferences({ solutionDTO }, Boolean(solutionDTO.genericProductVariety));
  return {
    channelId: greChannelId,
    marketId: greMarketId,
    traderId: Number(traderId),
    status: "TRADER_CENTER_SOLUTION_STATUS.PUBLISHED",
    solutionDTO,
  };
}

async function buildGreServicePublishPayload(
  payload: Record<string, unknown>,
  solutionId: number,
  traderId: string,
  hierarchy: {
    genericProductId: string;
    primaryApplicationId: string;
    solutionTagList: Record<string, unknown>[];
  },
  offeringType: {
    offeringGroupCode: string;
    offeringSubTypeCode: string;
  },
  sessionId: string,
) {
  const offeringName = requireString(payload.offering_name);
  const offeringDescription = normalizeRichText(payload.about_offering_html || payload.about_offering_text);
  const trainerName = requireString(payload.trainer_name);
  const trainerEmail = requireString(payload.trainer_email).toLowerCase();
  const trainerPhone = requireString(payload.trainer_phone);
  const trainerDetails = normalizeRichText(payload.trainer_details_text || payload.trainer_details);
  const languages = normalizeLanguageArray(payload.languages);
  const geographies = asStringArray(payload.geographies);
  const duration = requireString(payload.duration);
  const durationUnit = requireString(payload.duration_unit || "Days");
  const prerequisites = requireString(payload.prerequisites);
  const locationAvailability = asStringArray(payload.location_availability);
  const serviceCost = requireString(payload.service_cost || "0");
  const serviceCostUnit = requireString(payload.service_cost_unit || "Can be quoted after finalising scope");
  const supportPostService = requireString(payload.support_post_service) || "Not Provided";
  const supportPostServiceCost = requireString(payload.support_post_service_cost) || "Not Applicable";
  const deliveryMode = requireString(payload.delivery_mode) || "Offline";
  const certificationOffered = requireString(payload.certification_offered || "Not Provided");
  const costRemarks = requireString(payload.cost_remarks);

  if (!offeringName) throw new Error("Offering Name is required.");
  if (!trainerName || !trainerEmail || !trainerPhone) throw new Error("Trainer name, email, and phone are required.");
  if (!languages.length) throw new Error("At least one language is required.");
  if (!geographies.length) throw new Error("At least one geography is required.");
  if (!duration) throw new Error("Duration is required.");
  if (!prerequisites) throw new Error("Prerequisites are required.");
  if (!locationAvailability.length) throw new Error("At least one location availability choice is required.");
  const languageValues = await resolveGreChipValues("CLASS.TRAINING_LANGUAGE", languages, sessionId);
  const locationValues = await resolveGreChipValues(
    "CLASS.SERVICE_LOCATION_AVAILABILITY",
    locationAvailability,
    sessionId,
    {
      "at service provider": ["provider", "provider end"],
      "at service seeker": ["seeker", "seeker end"],
      "others": ["other"],
    },
  );
  const geographyValues = await resolveGreLocationValues(geographies, sessionId);
  const supportPostServiceOptions = await fetchGreProductRefData("CLASS.POST_SERVICE", sessionId);
  const supportPostServiceCostOptions = await fetchGreProductRefData("CLASS.POST_SERVICE_COST", sessionId);
  const deliveryModeOptions = await fetchGreProductRefData("CLASS.SESSION_AVAILABILITY", sessionId);
  const supportPostServiceOption = findGreRefDataOption(supportPostServiceOptions, supportPostService)
    || supportPostServiceOptions[0];
  const supportPostServiceCostOption = findGreRefDataOption(supportPostServiceCostOptions, supportPostServiceCost)
    || supportPostServiceCostOptions[0];
  const deliveryModeOption = findGreRefDataOption(deliveryModeOptions, deliveryMode)
    || deliveryModeOptions.find((option) => normalizeComparable(option.value || option.name || option.code).includes("offline"))
    || deliveryModeOptions[0];
  const certificationOption = findGreRefDataOption(
    await fetchGreProductRefData("CLASS.CERTIFICATION", sessionId),
    certificationOffered,
  );
  if (!supportPostServiceOption || !supportPostServiceCostOption || !deliveryModeOption || !certificationOption) {
    throw new Error("One or more GRE service dropdown values could not be mapped.");
  }

  const generatedSuffix = Date.now();
  const productCode = `MARKIFY_PRODUCT._${generatedSuffix}`;
  const skuCode = `MARKIFY_SKU._${generatedSuffix}`;
  const skuSpecs = [
    buildGreSpecificationEntry(greServiceSpecTemplate[0], trainerName),
    buildGreSpecificationEntry(greServiceSpecTemplate[1], trainerEmail),
    buildGreSpecificationEntry(greServiceSpecTemplate[2], "", languageValues),
    buildGreSpecificationEntry(greServiceSpecTemplate[3], "", geographyValues),
    buildGreSpecificationEntry(greServiceSpecTemplate[4], trainerPhone),
    buildGreSpecificationEntry(greServiceSpecTemplate[5], trainerDetails),
    buildGreSpecificationEntry(greServiceSpecTemplate[6], `${duration} ${durationUnit}`.trim()),
    buildGreSpecificationEntry(greServiceSpecTemplate[7], prerequisites),
    buildGreSpecificationEntry(greServiceSpecTemplate[8], "", locationValues),
    buildGreSpecificationEntry(greServiceSpecTemplate[9], `${serviceCost} ${serviceCostUnit}`.trim()),
    buildGreSpecificationEntry(greServiceSpecTemplate[10], costRemarks),
    buildGreSpecificationEntry(greServiceSpecTemplate[11], requireString(supportPostServiceOption.value || supportPostServiceOption.name)),
    buildGreSpecificationEntry(greServiceSpecTemplate[12], requireString(supportPostServiceCostOption.value || supportPostServiceCostOption.name)),
    buildGreSpecificationEntry(greServiceSpecTemplate[13], requireString(deliveryModeOption.value || deliveryModeOption.name)),
    buildGreSpecificationEntry(greServiceSpecTemplate[14], requireString(certificationOption.value || certificationOption.name)),
    buildGreSpecificationEntry(greServiceSpecTemplate[15], "", []),
  ];

  return {
    customProductDTOS: [
      {
        channelId: greChannelId,
        code: productCode,
        customProductSKUDTOs: [
          {
            code: skuCode,
            description: buildGreTextList(offeringDescription),
            id: 0,
            isDefaultSKU: true,
            name: buildGreTextList(offeringName),
            productSkuKind: "PRODUCT_SKU_KIND.PACKAGED",
            discountPercentage: 0,
            mrp: {
              currency: "INR",
              id: 0,
              value: parseNumber(serviceCost, 0).toString(),
            },
            quantity: {
              id: 0,
              uoM: "Units",
              value: 0,
            },
            productSKUTagList: hierarchy.solutionTagList,
            productSkuSpecificationList: skuSpecs,
            skuSubType: offeringType.offeringSubTypeCode,
            skuType: offeringType.offeringGroupCode,
          },
        ],
        description: buildGreTextList(offeringDescription),
        genericProductId: parseNumber(hierarchy.genericProductId, 0),
        id: 0,
        isMarketChannelProduct: true,
        name: buildGreTextList(offeringName),
        productKind: "PRODUCT_KIND.PACKAGED",
        solutionId,
        traderId: Number(traderId),
        subType: offeringType.offeringSubTypeCode,
        type: offeringType.offeringGroupCode,
        varietyId: parseNumber(hierarchy.primaryApplicationId, 0),
      },
    ],
    solutionId,
    marketId: greMarketId,
    traderId: Number(traderId),
    channelId: greChannelId,
  };
}

async function syncApprovedSolutionToGre(payload: Record<string, unknown>) {
  const sessionId = await loginToGre();
  const traderId = requireString(payload.existing_trader_id);
  if (!traderId) throw new Error("Approved GRE supplier id is required for solution sync.");

  const hierarchy = await resolveGreSolutionHierarchy(payload, sessionId);
  const offeringType = await resolveGreOfferingTypeAndSubType(payload, sessionId);
  const solutionPayload = buildGreSolutionCreatePayload(payload, hierarchy, traderId);
  const { data: solutionData } = await requestGreGatewayJson(
    "/commons-market-service/api/v1/tma-channel-solution",
    "POST",
    solutionPayload,
    sessionId,
  );
  const solutionRecord = extractGreResponseRecord(solutionData);
  const solutionId = parseNumber(solutionRecord?.id || (solutionRecord?.solutionDTO as Record<string, unknown>)?.id, 0);
  if (!solutionId) throw new Error("GRE solution create did not return a solution id.");

  const publishPayload = await buildGreServicePublishPayload(payload, solutionId, traderId, hierarchy, offeringType, sessionId);
  const { data: publishData } = await requestGreGatewayJson(
    "/commons-market-service/api/v2/trader-center-product/publish-solution-product",
    "POST",
    publishPayload,
    sessionId,
  );
  const publishRecord = extractGreResponseRecord(publishData);
  const firstProduct = Array.isArray(publishRecord?.customProductDTOS)
    ? firstArrayObject(publishRecord.customProductDTOS)
    : Array.isArray(publishRecord?.customProductDTOs)
      ? firstArrayObject(publishRecord.customProductDTOs)
      : publishRecord?.customProductDTO && typeof publishRecord.customProductDTO === "object"
        ? publishRecord.customProductDTO as Record<string, unknown>
        : null;
  const firstSku = firstArrayObject((firstProduct?.customProductSKUDTOs as unknown[]) || []);

  return {
    solutionId,
    offeringId: parseNumber(firstProduct?.id, 0) || null,
    skuId: parseNumber(firstSku?.id, 0) || null,
  };
}

// ===== GRE SOLUTION SYNC: New builder functions & admin actions =====

// Types for the new sync feature
type GrePayloadBundle = {
  solutionCreate: Record<string, unknown>;
  productPublish: Record<string, unknown>;
  submitReview: Record<string, unknown>;
  approve: Record<string, unknown>;
  warnings: InterpretationWarning[];
  greTraderId: string;
};

type InterpretationWarning = {
  field: string;
  localValue: unknown;
  greSpec: { paramName: string; specCode: string; dataType: string; customRefClass?: string; isMandatory: boolean; isMultiValued: boolean };
  resolution: "exact" | "fallback" | "blocker";
  resolvedValue: unknown;
  greOptions?: string[];
  overrideInput?: boolean;
};

type GreSyncSettings = {
  buttonEnabled: boolean;
  createEnabled: boolean;
  dryRunOnly: boolean;
  allowedOfferingIds: string[];
  circuitOpen: boolean;
};

async function getGreSyncSettings(): Promise<GreSyncSettings> {
  try {
    const { data, error } = await adminClient.from("gre_mis_settings").select("key, value_json, value_text").in("key", [
      "solution_sync_button_enabled",
      "solution_sync_create_enabled",
      "solution_sync_dry_run_only",
      "solution_sync_allowed_offering_ids",
      "solution_sync_circuit_open",
    ]);
    if (error) throw error;
    const map = new Map<string, unknown>();
    for (const row of data || []) {
      map.set(row.key, row.value_json ?? row.value_text);
    }
    return {
      buttonEnabled: (map.get("solution_sync_button_enabled") as boolean) ?? false,
      createEnabled: (map.get("solution_sync_create_enabled") as boolean) ?? false,
      dryRunOnly: (map.get("solution_sync_dry_run_only") as boolean) ?? true,
      allowedOfferingIds: (map.get("solution_sync_allowed_offering_ids") as string[]) ?? [],
      circuitOpen: (map.get("solution_sync_circuit_open") as boolean) ?? false,
    };
  } catch {
    return { buttonEnabled: false, createEnabled: false, dryRunOnly: true, allowedOfferingIds: [], circuitOpen: false };
  }
}

async function logGreSyncEvent(params: {
  localOfferingId: string;
  action: string;
  step: string;
  httpStatus?: number;
  requestFingerprint?: string;
  responseFingerprint?: string;
  greIds?: Record<string, unknown>;
  errorSanitised?: string;
  verificationResult?: Record<string, unknown>;
  actorEmail: string;
}) {
  try {
    await adminClient.from("gre_solution_upload_events").insert({
      local_offering_id: params.localOfferingId,
      action: params.action,
      step: params.step,
      http_status: params.httpStatus ?? null,
      gre_request_fingerprint: params.requestFingerprint ?? null,
      gre_response_fingerprint: params.responseFingerprint ?? null,
      gre_ids: params.greIds ?? null,
      error_sanitised: params.errorSanitised ?? null,
      verification_result: params.verificationResult ?? null,
      actor_email: params.actorEmail,
    });
  } catch {
    // Best-effort logging; never block the main flow
  }
}

async function verifySyncedGreLinkOnGre(
  link: Record<string, unknown> | null | undefined,
  sessionId: string,
) {
  const solutionId = parseNumber(link?.gre_solution_id, 0);
  if (!solutionId) {
    return { exists: false, reason: "Missing GRE solution ID on local sync link." };
  }
  try {
    const { data } = await requestGreGatewayJson(
      `/commons-product-service/api/v1/solution/market?marketId=5&solutionId=${solutionId}`,
      "GET",
      undefined,
      sessionId,
    );
    const record = extractGreEntityRecord(data);
    const solutionStatus = requireString(record?.status);
    const reportRow = await findGreSolutionInGovernorReport(sessionId, solutionId);
    const marketStatus = reportRow ? requireString(reportRow.marketSolutionStatus) : "";
    const exists = solutionStatus === "SOLUTION_STATUS.PUBLISHED" &&
      marketStatus === "TMA_CHANNEL_SOLUTION_PUBLISH_STATUS.PUBLISHED";
    return {
      exists,
      solutionId,
      solutionStatus,
      marketStatus,
      reason: exists ? "" : `GRE read-back did not find a published market listing for solution ${solutionId}.`,
    };
  } catch (error) {
    return {
      exists: false,
      solutionId,
      reason: error instanceof Error ? error.message : String(error),
    };
  }
}

function fingerprint(obj: unknown): string {
  try {
    const str = JSON.stringify(obj, Object.keys(obj as Record<string, unknown>).sort());
    return requireString(str).slice(0, 256);
  } catch {
    return "unknown";
  }
}

// ---- Service builder (extracted from existing syncApprovedSolutionToGre) ----
async function buildGreServiceSolutionPayloads(
  payload: Record<string, unknown>,
  hierarchy: { genericProduct: Record<string, unknown>; genericProductVariety?: Record<string, unknown> | null; solutionTagList: Record<string, unknown>[] },
  traderId: string,
  sessionId: string,
): Promise<GrePayloadBundle> {
  const warnings: InterpretationWarning[] = [];
  const greTraderId = await resolveGreTraderId(payload, sessionId);
  const resolvedTraderId = greTraderId || traderId;

  const solutionCreate = buildGreSolutionCreatePayload(payload, hierarchy, resolvedTraderId);
  const offeringType = await resolveGreOfferingTypeAndSubType(payload, sessionId);
  const productPublish = await buildGreServicePublishPayload(payload, 0, resolvedTraderId, hierarchy, offeringType, sessionId);

  // Build submit-review payload (stage 3)
  const submitReview = structuredClone(solutionCreate);
  submitReview.solutionDTO = { ...submitReview.solutionDTO, status: "SOLUTION_STATUS.PENDING_REVIEW" };
  submitReview.status = "TRADER_CENTER_SOLUTION_STATUS.DRAFT";

  // Build approve payload (stage 4) - will be filled in after GET /solution/market
  const approve = structuredClone(submitReview);
  approve.solutionDTO = { ...approve.solutionDTO, status: "SOLUTION_STATUS.PUBLISHED" };
  approve.status = "TRADER_CENTER_SOLUTION_STATUS.PUBLISHED";

  // Interpretation warnings for Service
  const addWarning = (w: InterpretationWarning) => warnings.push(w);

  // SOLUTION_WHO_CAN_AVAIL: local text -> GRE codes
  const audience = asStringArray(payload.solution_audience);
  if (audience.length) {
    addWarning({
      field: "SOLUTION_WHO_CAN_AVAIL (Solution)",
      localValue: audience.join(", "),
      greSpec: { paramName: "Who Can avail it?", specCode: "SOLUTION_WHO_CAN_AVAIL", dataType: "CHIP", customRefClass: "CLASS.COMMUNITY_ENTITIES", isMandatory: true, isMultiValued: true },
      resolution: "exact",
      resolvedValue: audience.map((a, i) => ({ value: [{ text: a, languageCode: "ENG" }], sequence: i })),
      greOptions: ["COMMUNITY_ENTITIES.INDIVIDUALS", "COMMUNITY_ENTITIES.GROUPS", "COMMUNITY_ENTITIES.SHGS", "COMMUNITY_ENTITIES.ORGANISATIONS"],
    });
  }

  // SO_LOCATION_AVAILABILITY: fallback used
  const locAvail = asStringArray(payload.location_availability);
  if (locAvail.length) {
    addWarning({
      field: "SO_LOCATION_AVAILABILITY",
      localValue: locAvail.join(", "),
      greSpec: { paramName: "Location Availability", specCode: "SO_LOCATION_AVAILABILITY", dataType: "CHIP", customRefClass: "CLASS.SERVICE_LOCATION_AVAILABILITY", isMandatory: true, isMultiValued: true },
      resolution: "fallback",
      resolvedValue: "SERVICE_LOCATION_AVAILABILITY.PROVIDER_END",
      greOptions: ["SERVICE_LOCATION_AVAILABILITY.PROVIDER_END", "SERVICE_LOCATION_AVAILABILITY.CUSTOMER_END", "SERVICE_LOCATION_AVAILABILITY.BOTH"],
    });
  }

  const supportPostService = requireString(payload.support_post_service);
  addWarning({
    field: "SO_SUPPORT_POST_SERVICE",
    localValue: supportPostService || "(empty)",
    greSpec: { paramName: "Support Post Service", specCode: "SO_SUPPORT_POST_SERVICE", dataType: "CHIP", customRefClass: "CLASS.POST_SERVICE", isMandatory: true, isMultiValued: false },
    resolution: supportPostService ? "exact" : "fallback",
    resolvedValue: supportPostService || "Not Provided",
    greOptions: ["Provided", "Not Provided"],
  });

  const supportPostServiceCost = requireString(payload.support_post_service_cost);
  addWarning({
    field: "SO_SUPPORT_POST_SERVICE_COST",
    localValue: supportPostServiceCost || "(empty)",
    greSpec: { paramName: "Support Post Service Cost", specCode: "SO_SUPPORT_POST_SERVICE_COST", dataType: "CHIP", customRefClass: "CLASS.POST_SERVICE_COST", isMandatory: true, isMultiValued: false },
    resolution: supportPostServiceCost ? "exact" : "fallback",
    resolvedValue: supportPostServiceCost || "Not Applicable",
    greOptions: ["Additional Cost Applies", "No Additional Cost", "Not Applicable"],
  });

  // SO_OFFERED_ONLINE_OR_OFFLINE: local free text -> GRE enum
  const deliveryMode = requireString(payload.delivery_mode);
  addWarning({
    field: "SO_OFFERED_ONLINE_OR_OFFLINE",
    localValue: deliveryMode || "(empty)",
    greSpec: { paramName: "Is it offered - Online or Offline?", specCode: "SO_OFFERED_ONLINE_OR_OFFLINE", dataType: "CHIP", customRefClass: "CLASS.SESSION_AVAILABILITY", isMandatory: true, isMultiValued: false },
    resolution: deliveryMode ? "exact" : "fallback",
    resolvedValue: deliveryMode || "Offline",
    greOptions: ["SESSION_AVAILABILITY.ONLINE", "SESSION_AVAILABILITY.OFFLINE", "SESSION_AVAILABILITY.ONLINE_OFFLINE"],
  });

  return { solutionCreate, productPublish, submitReview, approve, warnings, greTraderId };
}

// ---- Product builder (from Product HAR) ----
async function buildGreProductSolutionPayloads(
  payload: Record<string, unknown>,
  hierarchy: { genericProduct: Record<string, unknown>; genericProductVariety?: Record<string, unknown> | null; solutionTagList: Record<string, unknown>[] },
  traderId: string,
  sessionId: string,
): Promise<GrePayloadBundle> {
  const warnings: InterpretationWarning[] = [];
  const greTraderId = await resolveGreTraderId(payload, sessionId);
  const resolvedTraderId = greTraderId || traderId;

  const solutionCreate = buildGreSolutionCreatePayload(payload, hierarchy, resolvedTraderId);
  const offeringType = await resolveGreOfferingTypeAndSubType(payload, sessionId);
  const sixMFactor = resolveProductSixMFactor(payload);

  // Product publish payload
  const generatedSuffix = Date.now();
  const productCode = `MARKIFY_PRODUCT._${generatedSuffix}`;
  const skuCode = `MARKIFY_SKU._${generatedSuffix}`;

  const addWarning = (w: InterpretationWarning) => warnings.push(w);

  // SOLUTION_WHO_CAN_AVAIL (Solution level) - text values
  const audience = asStringArray(payload.solution_audience);
  if (audience.length) {
    addWarning({
      field: "SOLUTION_WHO_CAN_AVAIL (Solution)",
      localValue: audience.join(", "),
      greSpec: { paramName: "Who Can avail it?", specCode: "SOLUTION_WHO_CAN_AVAIL", dataType: "CHIP", customRefClass: "CLASS.COMMUNITY_ENTITIES", isMandatory: true, isMultiValued: true },
      resolution: "exact",
      resolvedValue: audience.map((a, i) => ({ value: [{ text: a, languageCode: "ENG" }], sequence: i })),
      greOptions: ["COMMUNITY_ENTITIES.INDIVIDUALS", "COMMUNITY_ENTITIES.GROUPS", "COMMUNITY_ENTITIES.SHGS", "COMMUNITY_ENTITIES.ORGANISATIONS"],
    });
  }

  // PO_GRADE_CAPACITY - mandatory, no local field
  addWarning({
    field: "PO_GRADE_CAPACITY",
    localValue: "(missing locally)",
    greSpec: { paramName: "Grade/Capacity", specCode: "PO_GRADE_CAPACITY", dataType: "TEXT", customRefClass: undefined, isMandatory: true, isMultiValued: false },
    resolution: "blocker",
    resolvedValue: "BLOCKS UPLOAD — provide override",
    overrideInput: true,
  });

  // PO_COST - mandatory NUMBER, no local field
  addWarning({
    field: "PO_COST",
    localValue: "(missing locally)",
    greSpec: { paramName: "Cost", specCode: "PO_COST", dataType: "NUMBER", customRefClass: undefined, isMandatory: true, isMultiValued: false },
    resolution: "blocker",
    resolvedValue: "BLOCKS UPLOAD — provide override (1–100000000)",
    overrideInput: true,
  });

  // PO_LEAD_TIME
  const leadTime = requireString(payload.lead_time);
  addWarning({
    field: "PO_LEAD_TIME",
    localValue: leadTime || "(empty)",
    greSpec: { paramName: "Lead Time", specCode: "PO_LEAD_TIME", dataType: "TEXT", customRefClass: undefined, isMandatory: false, isMultiValued: false },
    resolution: leadTime ? "exact" : "fallback",
    resolvedValue: leadTime || "1 month",
  });

  // PO_BROCHURE - optional ATTACHMENT
  const brochureUrl = requireString(payload.product_brochure_url);
  addWarning({
    field: "PO_BROCHURE",
    localValue: brochureUrl || "(empty)",
    greSpec: { paramName: "Product Brochure", specCode: "PO_BROCHURE", dataType: "ATTACHMENT", customRefClass: undefined, isMandatory: false, isMultiValued: true },
    resolution: brochureUrl ? "exact" : "exact",
    resolvedValue: brochureUrl || "",
  });

  // PO_SUPPORT
  const support = requireString(payload.support_contact);
  addWarning({
    field: "PO_SUPPORT",
    localValue: support || "(empty)",
    greSpec: { paramName: "Support", specCode: "PO_SUPPORT", dataType: "TEXT", customRefClass: undefined, isMandatory: false, isMultiValued: false },
    resolution: support ? "exact" : "exact",
    resolvedValue: support || "Support Team",
  });

  // PO_MOBILE
  const mobile = requireString(payload.contact_phone);
  addWarning({
    field: "PO_MOBILE",
    localValue: mobile || "(empty)",
    greSpec: { paramName: "Contact Number", specCode: "PO_MOBILE", dataType: "TEXT", customRefClass: undefined, isMandatory: false, isMultiValued: false },
    resolution: mobile ? "exact" : "exact",
    resolvedValue: mobile || "+919876543210",
  });

  // SOLUTION_WHO_CAN_AVAIL (SKU level) - CODES required
  if (audience.length) {
    addWarning({
      field: "SOLUTION_WHO_CAN_AVAIL (SKU)",
      localValue: audience.join(", "),
      greSpec: { paramName: "Who Can avail it?", specCode: "SOLUTION_WHO_CAN_AVAIL", dataType: "CHIP", customRefClass: "CLASS.COMMUNITY_ENTITIES", isMandatory: true, isMultiValued: true },
      resolution: "fallback",
      resolvedValue: ["COMMUNITY_ENTITIES.INDIVIDUALS", "COMMUNITY_ENTITIES.GROUPS", "COMMUNITY_ENTITIES.SHGS", "COMMUNITY_ENTITIES.ORGANISATIONS"],
      greOptions: ["COMMUNITY_ENTITIES.INDIVIDUALS", "COMMUNITY_ENTITIES.GROUPS", "COMMUNITY_ENTITIES.SHGS", "COMMUNITY_ENTITIES.ORGANISATIONS"],
    });
  }

  // Build SKU specs
  const skuSpecs: Record<string, unknown>[] = [
    { specificationMaster: 88, value: "OVERRIDE_REQUIRED", sequence: 1 }, // PO_GRADE_CAPACITY
    { specificationMaster: 89, value: "OVERRIDE_REQUIRED", sequence: 3 }, // PO_COST
    { specificationMaster: 90, value: leadTime || "1 month", sequence: 4 }, // PO_LEAD_TIME
    { specificationMaster: 91, value: "", specificationValues: brochureUrl ? [{ value: [{ text: brochureUrl, languageCode: "ENG" }], sequence: 0 }] : [], sequence: 5 }, // PO_BROCHURE
    { specificationMaster: 92, value: support || "Support Team", sequence: 6 }, // PO_SUPPORT
    { specificationMaster: 144, value: mobile || "+919876543210", sequence: 7 }, // PO_MOBILE
    { specificationMaster: 71, value: "", specificationValues: audience.map((a, i) => ({ code: `COMMUNITY_ENTITIES.${a.toUpperCase().replace(/\s+/g, "_")}`, sequence: i, value: [{ text: a, languageCode: "ENG" }] })), sequence: 2 }, // SOLUTION_WHO_CAN_AVAIL (SKU)
  ];

  const productPublish = {
    customProductDTOS: [{
      channelId: greChannelId,
      code: productCode,
      customProductSKUDTOs: [{
        code: skuCode,
        description: buildGreTextList(requireString(payload.about_offering_html || payload.about_offering_text)),
        id: 0,
        isDefaultSKU: true,
        name: buildGreTextList(requireString(payload.offering_name)),
        productSkuKind: "PRODUCT_SKU_KIND.PACKAGED",
        discountPercentage: 0,
        mrp: { currency: "INR", id: 0, value: "OVERRIDE_REQUIRED" },
        quantity: { id: 0, uoM: "Units", value: 0 },
        productSKUTagList: hierarchy.solutionTagList,
        productSKUFactorList: sixMFactor ? [sixMFactor] : [],
        productSkuSpecificationList: skuSpecs,
        skuSubType: offeringType.offeringSubTypeCode,
        skuType: offeringType.offeringGroupCode,
      }],
      description: buildGreTextList(requireString(payload.about_offering_html || payload.about_offering_text)),
      genericProductId: parseNumber(hierarchy.genericProduct.id, 0),
      id: 0,
      isMarketChannelProduct: true,
      name: buildGreTextList(requireString(payload.offering_name)),
      productKind: "PRODUCT_KIND.PACKAGED",
      solutionId: 0,
      traderId: Number(resolvedTraderId),
      subType: offeringType.offeringSubTypeCode,
      type: offeringType.offeringGroupCode,
      varietyId: parseNumber(hierarchy.genericProductVariety?.id, 0),
    }],
    solutionId: 0,
    marketId: greMarketId,
    traderId: Number(resolvedTraderId),
    channelId: greChannelId,
  };

  // Submit-review payload
  const submitReview = structuredClone(solutionCreate);
  submitReview.solutionDTO = { ...submitReview.solutionDTO, status: "SOLUTION_STATUS.PENDING_REVIEW" };
  submitReview.status = "TRADER_CENTER_SOLUTION_STATUS.DRAFT";

  // Approve payload (filled after GET /solution/market)
  const approve = structuredClone(submitReview);
  approve.solutionDTO = { ...approve.solutionDTO, status: "SOLUTION_STATUS.PUBLISHED" };
  approve.status = "TRADER_CENTER_SOLUTION_STATUS.PUBLISHED";

  return { solutionCreate, productPublish, submitReview, approve, warnings, greTraderId };
}

function extractFirstGreNumericValue(value: string) {
  const normalized = requireString(value).replace(/,/g, "");
  const match = normalized.match(/\d+(?:\.\d+)?/);
  return match ? match[0] : "";
}

function resolveProductSixMFactor(payload: Record<string, unknown>) {
  const signals = [
    requireString(payload.domain_6m),
    requireString(payload.offering_type),
    requireString(payload.offering_name),
    ...asStringArray(payload.tags),
  ].join(" ").toLowerCase();

  if (/\b(raw material|material supply|product bought|raw material bought|kid livestock supply|breeding stock|buck|doe|kid)\b/.test(signals)) {
    return { code: "6M.MATERIAL", value: "Material" };
  }
  if (/\b(machine|machinery|plant setup|equipment)\b/.test(signals)) {
    return { code: "6M.MACHINE", value: "Machine" };
  }
  if (/\b(market support|market)\b/.test(signals)) {
    return { code: "6M.MARKET", value: "Market" };
  }
  if (/\b(financial support|finance|money)\b/.test(signals)) {
    return { code: "6M.MONEY", value: "Money" };
  }
  return null;
}

function normalizeGreProductPayloadFromLocalFields(bundle: GrePayloadBundle, payload: Record<string, unknown>) {
  const sku = ((bundle.productPublish?.customProductDTOS as Record<string, unknown>[] | undefined)?.[0]
    ?.customProductSKUDTOs as Record<string, unknown>[] | undefined)?.[0];
  const specs = Array.isArray(sku?.productSkuSpecificationList)
    ? sku.productSkuSpecificationList as Record<string, unknown>[]
    : [];
  const gradeCapacity = requireString(payload.grade_capacity);
  const productCost = requireString(payload.product_cost);
  const numericProductCost = extractFirstGreNumericValue(productCost);
  const leadTime = requireString(payload.lead_time);
  const supportBase = requireString(payload.support_details || payload.support_contact);
  const support = productCost && numericProductCost && normalizeComparable(productCost) !== normalizeComparable(numericProductCost)
    ? [supportBase, `Cost note: ${productCost}`].filter(Boolean).join("\n")
    : supportBase;
  const mobile = requireString(payload.trainer_phone || payload.submitter_phone || payload.contact_phone || payload.contact_details);

  const setSpecValue = (specId: number, value: string) => {
    const spec = specs.find((entry) => parseNumber(entry.specificationMaster, 0) === specId);
    if (spec) spec.value = value;
  };
  if (gradeCapacity) setSpecValue(88, gradeCapacity);
  if (numericProductCost) setSpecValue(89, numericProductCost);
  if (leadTime) setSpecValue(90, leadTime);
  if (support) setSpecValue(92, support);
  if (mobile) setSpecValue(144, mobile);
  if (sku?.mrp && typeof sku.mrp === "object" && numericProductCost) {
    (sku.mrp as Record<string, unknown>).value = numericProductCost;
  }

  bundle.warnings = bundle.warnings.map((warning) => {
    if (warning.field === "PO_GRADE_CAPACITY" && gradeCapacity) {
      return { ...warning, localValue: gradeCapacity, resolution: "exact", resolvedValue: gradeCapacity, overrideInput: false };
    }
    if (warning.field === "PO_COST" && numericProductCost) {
      return {
        ...warning,
        localValue: productCost,
        resolution: normalizeComparable(productCost) === normalizeComparable(numericProductCost) ? "exact" : "fallback",
        resolvedValue: numericProductCost,
        overrideInput: false,
      };
    }
    if (warning.field === "PO_SUPPORT" && support) {
      return { ...warning, localValue: support, resolution: "exact", resolvedValue: support };
    }
    if (warning.field === "PO_MOBILE" && mobile) {
      return { ...warning, localValue: mobile, resolution: "exact", resolvedValue: mobile };
    }
    return warning;
  });
}

function normalizeGreKnowledgePayloadFromLocalFields(bundle: GrePayloadBundle, payload: Record<string, unknown>) {
  const sku = ((bundle.productPublish?.customProductDTOS as Record<string, unknown>[] | undefined)?.[0]
    ?.customProductSKUDTOs as Record<string, unknown>[] | undefined)?.[0];
  const specs = Array.isArray(sku?.productSkuSpecificationList)
    ? sku.productSkuSpecificationList as Record<string, unknown>[]
    : [];
  const contentUrl = requireString(
    payload.knowledge_content_url ||
    payload.knowledge_document_url ||
    payload.knowledge_video_url ||
    payload.product_brochure_url ||
    payload.service_brochure_url,
  );
  const mobile = requireString(payload.trainer_phone || payload.submitter_phone || payload.contact_phone || payload.contact_details);

  const setSpecValue = (specId: number, value: string) => {
    const spec = specs.find((entry) => parseNumber(entry.specificationMaster, 0) === specId);
    if (spec) spec.value = value;
  };
  if (contentUrl) setSpecValue(93, contentUrl);
  if (mobile) setSpecValue(101, mobile);

  bundle.warnings = bundle.warnings.map((warning) => {
    if (warning.field === "KO_CONTENT" && contentUrl) {
      return { ...warning, localValue: contentUrl, resolution: "exact", resolvedValue: contentUrl, overrideInput: false };
    }
    if (warning.field === "KO_MOBILE" && mobile) {
      return { ...warning, localValue: mobile, resolution: "exact", resolvedValue: mobile };
    }
    return warning;
  });
}

function greWarningValueKey(value: unknown) {
  try {
    return JSON.stringify(value);
  } catch {
    return String(value);
  }
}

function isGreWarningAcknowledged(warning: InterpretationWarning, acknowledgedWarnings: InterpretationWarning[]) {
  const warningValue = greWarningValueKey(warning.resolvedValue);
  return acknowledgedWarnings.some((ack) =>
    ack.field === warning.field &&
    greWarningValueKey(ack.resolvedValue) === warningValue
  );
}

// ---- Knowledge builder (from Knowledge HAR) ----
async function buildGreKnowledgeSolutionPayloads(
  payload: Record<string, unknown>,
  hierarchy: { genericProduct: Record<string, unknown>; genericProductVariety?: Record<string, unknown> | null; solutionTagList: Record<string, unknown>[] },
  traderId: string,
  sessionId: string,
): Promise<GrePayloadBundle> {
  const warnings: InterpretationWarning[] = [];
  const greTraderId = await resolveGreTraderId(payload, sessionId);
  const resolvedTraderId = greTraderId || traderId;

  const solutionCreate = buildGreSolutionCreatePayload(payload, hierarchy, resolvedTraderId);
  const offeringType = await resolveGreOfferingTypeAndSubType(payload, sessionId);

  const generatedSuffix = Date.now();
  const productCode = `MARKIFY_PRODUCT._${generatedSuffix}`;
  const skuCode = `MARKIFY_SKU._${generatedSuffix}`;

  const addWarning = (w: InterpretationWarning) => warnings.push(w);

  // SOLUTION_WHO_CAN_AVAIL (Solution level)
  const audience = asStringArray(payload.solution_audience);
  if (audience.length) {
    addWarning({
      field: "SOLUTION_WHO_CAN_AVAIL (Solution)",
      localValue: audience.join(", "),
      greSpec: { paramName: "Who Can avail it?", specCode: "SOLUTION_WHO_CAN_AVAIL", dataType: "CHIP", customRefClass: "CLASS.COMMUNITY_ENTITIES", isMandatory: true, isMultiValued: true },
      resolution: "exact",
      resolvedValue: audience.map((a, i) => ({ value: [{ text: a, languageCode: "ENG" }], sequence: i })),
      greOptions: ["COMMUNITY_ENTITIES.INDIVIDUALS", "COMMUNITY_ENTITIES.GROUPS", "COMMUNITY_ENTITIES.SHGS", "COMMUNITY_ENTITIES.ORGANISATIONS"],
    });
  }

  // KO_CONTENT - mandatory ATTACHMENT
  const contentUrl = requireString(payload.knowledge_content_url);
  addWarning({
    field: "KO_CONTENT",
    localValue: contentUrl || "(missing locally)",
    greSpec: { paramName: "Knowledge Offering Content", specCode: "KO_CONTENT", dataType: "ATTACHMENT", customRefClass: undefined, isMandatory: true, isMultiValued: false },
    resolution: contentUrl ? "exact" : "blocker",
    resolvedValue: contentUrl || "BLOCKS UPLOAD — provide S3 URL",
    overrideInput: !contentUrl,
  });

  // KO_MOBILE - optional
  const mobile = requireString(payload.contact_phone);
  addWarning({
    field: "KO_MOBILE",
    localValue: mobile || "(empty)",
    greSpec: { paramName: "Contact Details", specCode: "KO_MOBILE", dataType: "TEXT", customRefClass: undefined, isMandatory: false, isMultiValued: false },
    resolution: "exact",
    resolvedValue: mobile || "Test, +919826022117",
  });

  // Knowledge SKU specs (only 2)
  const skuSpecs: Record<string, unknown>[] = [
    { specificationMaster: 93, value: contentUrl || "OVERRIDE_REQUIRED", sequence: 1 }, // KO_CONTENT
    { specificationMaster: 101, value: mobile || "Test, +919826022117", sequence: 2 }, // KO_MOBILE
  ];

  const productPublish = {
    customProductDTOS: [{
      channelId: greChannelId,
      code: productCode,
      customProductSKUDTOs: [{
        code: skuCode,
        description: buildGreTextList(requireString(payload.about_offering_html || payload.about_offering_text)),
        id: 0,
        isDefaultSKU: true,
        name: buildGreTextList(requireString(payload.offering_name)),
        productSkuKind: "PRODUCT_SKU_KIND.PACKAGED",
        discountPercentage: 0,
        mrp: { currency: "INR", id: 0, value: "0" },
        quantity: { id: 0, uoM: "Units", value: 0 },
        productSKUTagList: hierarchy.solutionTagList,
        productSkuSpecificationList: skuSpecs,
        skuSubType: offeringType.offeringSubTypeCode,
        skuType: offeringType.offeringGroupCode,
      }],
      description: buildGreTextList(requireString(payload.about_offering_html || payload.about_offering_text)),
      genericProductId: parseNumber(hierarchy.genericProduct.id, 0),
      id: 0,
      isMarketChannelProduct: true,
      name: buildGreTextList(requireString(payload.offering_name)),
      productKind: "PRODUCT_KIND.PACKAGED",
      solutionId: 0,
      traderId: Number(resolvedTraderId),
      subType: offeringType.offeringSubTypeCode,
      type: offeringType.offeringGroupCode,
      varietyId: parseNumber(hierarchy.genericProductVariety?.id, 0),
    }],
    solutionId: 0,
    marketId: greMarketId,
    traderId: Number(resolvedTraderId),
    channelId: greChannelId,
  };

  const submitReview = structuredClone(solutionCreate);
  submitReview.solutionDTO = { ...submitReview.solutionDTO, status: "SOLUTION_STATUS.PENDING_REVIEW" };
  submitReview.status = "TRADER_CENTER_SOLUTION_STATUS.DRAFT";

  const approve = structuredClone(submitReview);
  approve.solutionDTO = { ...approve.solutionDTO, status: "SOLUTION_STATUS.PUBLISHED" };
  approve.status = "TRADER_CENTER_SOLUTION_STATUS.PUBLISHED";

  return { solutionCreate, productPublish, submitReview, approve, warnings, greTraderId };
}

// ---- Helper to resolve GRE trader ID from local trader ----
interface GreResolvedVariety {
  id: string;
  name: string;
  variety?: Record<string, unknown>;
}

async function resolveGreVarietyId(
  offering: Record<string, unknown>,
  genericProductId: string,
  genericApplicationIdFromUI: number,
  sessionId: string,
): Promise<GreResolvedVariety | null> {
  const localAppId = requireString(offering.primary_application_id);
  if (localAppId) {
    const localAppName = requireString(offering.primary_application);
    return { id: String(localAppId), name: localAppName || "" };
  }
  if (genericApplicationIdFromUI > 0 && genericProductId) {
    try {
      const genericProduct = await fetchGreGenericProductDetail(genericProductId, sessionId);
      const varietyList = Array.isArray((genericProduct as Record<string, unknown>)?.genericProductVarietyList)
        ? (genericProduct as Record<string, unknown>).genericProductVarietyList as Record<string, unknown>[]
        : [];
      const matched = varietyList.find((v: Record<string, unknown>) => String(v.id) === String(genericApplicationIdFromUI));
      if (matched) {
        return {
          id: String(matched.id),
          name: extractGreEntityName(matched),
          variety: matched,
        };
      }
    } catch {}
  }
  const appName = requireString(offering.primary_application);
  const vcId = requireString(offering.primary_valuechain_id);
  if (appName && vcId) {
    try {
      const { data: sibling } = await adminClient
        .from("offerings")
        .select("primary_application_id")
        .eq("primary_valuechain_id", vcId)
        .eq("primary_application", appName)
        .not("primary_application_id", "is", null)
        .limit(1)
        .maybeSingle();
      if (sibling?.primary_application_id) {
        return { id: String(sibling.primary_application_id), name: appName };
      }
    } catch {}
  }
  if (genericProductId) {
    try {
      const product = await fetchGreGenericProductDetail(genericProductId, sessionId);
      const varietyList = Array.isArray((product as Record<string, unknown>)?.genericProductVarietyList)
        ? (product as Record<string, unknown>).genericProductVarietyList as Record<string, unknown>[]
        : [];
      const firstVariety = varietyList[0];
      if (firstVariety) {
        return {
          id: String(firstVariety.id),
          name: extractGreEntityName(firstVariety),
          variety: firstVariety,
        };
      }
    } catch {}
  }
  return null;
}

interface GreTraderContext {
  greTraderId: string;
  tenantId: string;
  profileId: string;
  orgName: string;
  tenantLoginCandidate: string;
}

async function resolveGreTraderContext(localTraderId: string): Promise<GreTraderContext> {
  if (!localTraderId) throw new Error("Trader ID required for GRE sync.");
  const { data: traderRec } = await adminClient
    .from("traders")
    .select("trader_id, trader_name, organisation_name, tenant_id, profile_id")
    .eq("trader_id", localTraderId)
    .maybeSingle();
  if (!traderRec) throw new Error(`Trader not found in local DB: ${localTraderId}`);
  const tenantId = requireString(traderRec.tenant_id);
  const profileId = requireString(traderRec.profile_id);
  if (!tenantId) throw new Error(`Trader ${localTraderId} has no tenant_id — cannot log in trader-scoped session.`);
  const orgName = requireString(traderRec.organisation_name) || requireString(traderRec.trader_name) || "";
  if (!orgName) throw new Error(`Trader ${localTraderId} has no organisation_name/trader_name — cannot derive tenantLogin candidate.`);
  const tenantLoginCandidate = orgName.trim().split(/\s+/).join("_");
  return {
    greTraderId: String(localTraderId),
    tenantId,
    profileId: profileId || "",
    orgName,
    tenantLoginCandidate,
  };
}

async function resolveGreTraderId(payload: Record<string, unknown>, _sessionId: string): Promise<string> {
  const localTraderId = requireString(payload.trader_id);
  if (!localTraderId) throw new Error("Trader ID required for GRE sync.");
  const { data: traderRec } = await adminClient.from("traders").select("trader_id").eq("trader_id", localTraderId).maybeSingle();
  if (!traderRec) throw new Error(`Trader not found in local DB: ${localTraderId}`);
  return localTraderId;
}

// ---- Admin Action: dryRunGreSolutionUpload ----
async function dryRunGreSolutionUpload(payload: Record<string, unknown>, actorEmail: string) {
  const { offeringId } = payload as { offeringId: string };
  if (!offeringId) throw new Error("offeringId is required");

  const settings = await getGreSyncSettings();
  if (!settings.buttonEnabled) {
    return { ok: false, message: "Solution sync is disabled via feature flag", payload: null, warnings: [] };
  }

  // Load local offering + solution + trader
  const { data: offering, error: offErr } = await adminClient.from("offerings").select("*").eq("offering_id", offeringId).single();
  if (offErr || !offering) throw new Error("Offering not found");

  const { data: solution, error: solErr } = await adminClient.from("solutions").select("*").eq("solution_id", offering.solution_id).single();
  if (solErr || !solution) throw new Error("Linked solution not found");

  const { data: trader, error: trdErr } = await adminClient.from("traders").select("*").eq("trader_id", offering.trader_id).single();
  if (trdErr || !trader) throw new Error("Trader not found");

  // Check category
  const category = requireString(offering.offering_category);
  if (category !== "Service offerings" && category !== "Product offerings" && category !== "Knowledge offerings") {
    throw new Error(`GRE sync not implemented for category: ${category}`);
  }

  // Resolve hierarchy (value chain / application)
  const traderContext = await resolveGreTraderContext(offering.trader_id);
  const sessionId = await loginToGreForTrader(
    traderContext,
    offeringId,
    actorEmail,
    requireString(payload.greTraderPassword),
  );
  const traderSessionScope = await verifyGreTraderSessionScope(sessionId, traderContext.greTraderId);
  await logGreSyncEvent({
    localOfferingId: offeringId,
    action: "dry_run",
    step: "trader_session_verified",
    httpStatus: 200,
    verificationResult: traderSessionScope,
    actorEmail,
  });
  const genericProductId = parseNumber(payload.generic_product_id, 0);
  const genericApplicationId = parseNumber(payload.generic_application_id, 0);

  let hierarchy: Record<string, unknown>;
  if (genericProductId > 0) {
    // User selected from GRE value chain dropdown — use the GRE product ID directly
    let genericProductDetail: Record<string, unknown>;
    try {
      genericProductDetail = await fetchGreGenericProductDetail(String(genericProductId), sessionId);
    } catch (err) {
      throw new Error("Could not fetch GRE product details for the selected value chain. The GRE API may be unavailable: " + (err instanceof Error ? err.message : String(err)));
    }
    const hierarchyLabels = await resolveLocalGreHierarchyLabels(String(genericProductId), String(genericApplicationId || ""));
    const genericProduct = normalizeGreGenericProductReference(genericProductDetail, String(genericProductId), hierarchyLabels.valueChain);
    const greProductCode = String(genericProduct.code || genericProduct.genericProductCode || "");
    const greProductName = extractGreEntityName(genericProduct);
    const varietyList = await fetchGreGenericProductApplications(String(genericProductId), sessionId);
    const selectedVariety = genericApplicationId > 0
      ? varietyList.find((v: Record<string, unknown>) => String(v.id || v.genericProductVarietyId) === String(genericApplicationId))
      : null;
    let resolvedVarietySource: Record<string, unknown> | null = selectedVariety || null;
    if (!resolvedVarietySource) {
      const helper = await resolveGreVarietyId(offering, String(genericProductId), genericApplicationId, sessionId);
      resolvedVarietySource = helper?.variety || (helper ? { id: helper.id, name: buildGreTextList(helper.name) } : null);
    }
    const appName = (resolvedVarietySource ? extractGreEntityName(resolvedVarietySource) : "") || hierarchyLabels.application;
    const appId = String(genericApplicationId || parseNumber(resolvedVarietySource?.id || resolvedVarietySource?.genericProductVarietyId, 0));
    const resolvedVariety = normalizeGreVarietyReference(resolvedVarietySource, appId, appName, greProductCode);
    const primaryTagCodeStr = buildGreTagIdentifierFromCode(greProductCode);
    const primaryVarietyTagCodeStr = appName ? buildGreVarietyTagIdentifier(greProductCode, appName) : "";

    let solutionTagList: Record<string, unknown>[] = [];
    try {
      solutionTagList = await buildGreTagEntriesFromCodes([primaryTagCodeStr, primaryVarietyTagCodeStr].filter(Boolean), sessionId);
    } catch {}

    hierarchy = {
      genericProductId: String(genericProductId),
      primaryApplicationId: appId,
      genericProduct,
      genericProductVariety: resolvedVariety || null,
      solutionTagList,
    };
  } else {
    // No product ID provided — try resolving from local DB with name-based lookup
    const combinedPayload = { ...offering, ...solution };
    const userValuechain = requireString(payload.primary_valuechain);
    const userApplication = requireString(payload.primary_application);
    if (userValuechain) combinedPayload.primary_valuechain = userValuechain;
    if (userApplication) combinedPayload.primary_application = userApplication;
    if (!requireString(combinedPayload.primary_valuechain) && !requireString(combinedPayload.primary_application)) {
      const inferredHierarchy = inferGreHierarchyFromLocalSignals(combinedPayload);
      if (inferredHierarchy) {
        combinedPayload.primary_valuechain = inferredHierarchy.primary_valuechain;
        combinedPayload.primary_application = inferredHierarchy.primary_application;
      }
    }
    if (!requireString(combinedPayload.primary_valuechain) && !requireString(combinedPayload.primary_application)) {
      const tags = asStringArray(offering.tags);
      if (tags.length >= 1) combinedPayload.primary_valuechain = tags[0];
      if (tags.length >= 2) combinedPayload.primary_application = tags[1];
      if (!requireString(combinedPayload.primary_application)) combinedPayload.primary_application = tags[0] || offering.offering_name || offering.offering_type;
    }
    try {
      hierarchy = await resolveGreSolutionHierarchy(combinedPayload, sessionId);
    } catch {
      const vcName = requireString(combinedPayload.primary_valuechain);
      const appName = requireString(combinedPayload.primary_application);
      if (!vcName) throw new Error("Primary Value Chain is required. Please select one from the dropdown.");
      // Fallback: fetch from GRE classifications by tag
      const tagCode = `TAG.COMMONS.GRE_VALUE_CHAIN.ENTREPRENEURSHIP.${vcName.toUpperCase().replace(/[^A-Z0-9]+/g, "_")}`;
      let genericProduct: Record<string, unknown> | null = null;
      try {
        const tags = await fetchGreTagsByCodes([tagCode], sessionId);
        const tag = tags.find((t: Record<string, unknown>) => requireString(t.identifier || t.tagCode || t.code) === tagCode);
        if (tag && tag.genericProductId) {
          genericProduct = await fetchGreGenericProductDetail(String(tag.genericProductId), sessionId);
        }
      } catch {}
      if (!genericProduct) {
        throw new Error(`Could not resolve GRE hierarchy for "${vcName}" -> "${appName || "(none)"}". Please select a valid Value Chain and Application from the dropdown.`);
      }
      const greProdId = String(genericProduct.id || genericProduct.genericProductId || "");
      const greProdCode = String(genericProduct.code || genericProduct.genericProductCode || "");
      const primaryTagCodeStr = buildGreTagIdentifierFromCode(greProdCode);
      const primaryVarietyTagCodeStr = buildGreVarietyTagIdentifier(greProdCode, appName);
      if (!greProdId) throw new Error("Could not resolve GRE product ID for the selected value chain.");
      const helper = await resolveGreVarietyId(offering, greProdId, 0, sessionId);
      const firstVarietyD = helper?.variety || (helper ? { id: helper.id, name: buildGreTextList(helper.name) } : null);
      let solutionTagList: Record<string, unknown>[] = [];
      try {
        solutionTagList = await buildGreTagEntriesFromCodes([tagCode, primaryVarietyTagCodeStr].filter(Boolean), sessionId);
      } catch {}
      hierarchy = {
        genericProductId: greProdId,
        primaryApplicationId: appName,
        genericProduct,
        genericProductVariety: firstVarietyD || null,
        solutionTagList,
      };
    }
  }
  const offeringType = await resolveGreOfferingTypeAndSubType({ ...offering, ...solution }, sessionId);

  // Build the combined payload with trader info from raw_payload if available
  const storedPayload = getStoredPayloadRecord(offering.raw_payload);
  const audienceList = asStringArray(storedPayload.solution_audience || offering.audience);
  const builderPayload = {
    ...offering,
    ...solution,
    ...(audienceList.length ? { solution_audience: audienceList } : { solution_audience: ["Individuals", "Groups", "SHGs", "Organisations"] }),
    existing_trader_id: String(offering.trader_id),
  };

  // Call appropriate builder
  let bundle: GrePayloadBundle;
  if (category === "Service offerings") {
    bundle = await buildGreServiceSolutionPayloads(builderPayload, hierarchy, offering.trader_id, sessionId);
  } else if (category === "Product offerings") {
    bundle = await buildGreProductSolutionPayloads(builderPayload, hierarchy, offering.trader_id, sessionId);
    normalizeGreProductPayloadFromLocalFields(bundle, builderPayload);
  } else {
    bundle = await buildGreKnowledgeSolutionPayloads(builderPayload, hierarchy, offering.trader_id, sessionId);
    normalizeGreKnowledgePayloadFromLocalFields(bundle, builderPayload);
  }
  validateGreSolutionCreateReferences(bundle.solutionCreate, genericApplicationId > 0);

  // Check whether this local record already has a GRE identity.
  const { data: existingLink } = await adminClient.from("gre_solution_links").select("*").eq("local_offering_id", offeringId).single();
  if (existingLink && (existingLink.upload_state === "synced" || existingLink.upload_state === "update_pending")) {
    const governorSession = await loginToGre();
    const grePresence = await verifySyncedGreLinkOnGre(existingLink, governorSession);
    if (existingLink.upload_state === "synced" && grePresence.exists) {
      return { ok: true, message: "Already synced to GRE", payload: bundle, warnings: bundle.warnings, linkState: existingLink, grePresence };
    }
    if (existingLink.upload_state === "update_pending" && grePresence.exists) {
      return {
        ok: true,
        message: "The edited local solution is pending a GRE update. Delete the previous solution on GRE before confirming the resync.",
        payload: bundle,
        warnings: bundle.warnings,
        linkState: existingLink,
        grePresence,
      };
    }
    return {
      ok: true,
      message: "The previous GRE sync link is stale. Confirm upload to recreate it on GRE.",
      payload: bundle,
      warnings: bundle.warnings,
      linkState: existingLink,
      grePresence,
    };
  }

  return { ok: true, payload: bundle, warnings: bundle.warnings, linkState: existingLink };
}

// ---- Admin Action: uploadLocalSolutionToGre ----
async function uploadLocalSolutionToGre(payload: Record<string, unknown>, actorEmail: string) {
  const { offeringId, acknowledgedWarnings, overrideValues, dryRun = true } = payload as {
    offeringId: string;
    acknowledgedWarnings: InterpretationWarning[];
    overrideValues: Record<string, unknown>;
    dryRun?: boolean;
  };
  if (!offeringId) throw new Error("offeringId is required");

  const settings = await getGreSyncSettings();
  if (!settings.buttonEnabled) throw new Error("Solution sync button is disabled");
  if (!settings.createEnabled) throw new Error("GRE create is disabled (solution_sync_create_enabled=false)");
  if (settings.dryRunOnly) {
    return { ok: true, dryRun: true, payload: null, message: "Dry-run only mode is enabled. Enable solution_sync_create_enabled and disable solution_sync_dry_run_only to perform actual uploads." };
  }
  if (settings.circuitOpen) throw new Error("Circuit breaker is open — manual reset required");
  if (settings.allowedOfferingIds.length > 0 && !settings.allowedOfferingIds.includes(offeringId)) {
    throw new Error("This offering is not on the canary allowlist");
  }

  // Load data
  const { data: offering, error: offErr } = await adminClient.from("offerings").select("*").eq("offering_id", offeringId).single();
  if (offErr || !offering) throw new Error("Offering not found");
  const { data: solution, error: solErr } = await adminClient.from("solutions").select("*").eq("solution_id", offering.solution_id).single();
  if (solErr || !solution) throw new Error("Linked solution not found");
  const { data: trader, error: trdErr } = await adminClient.from("traders").select("*").eq("trader_id", offering.trader_id).single();
  if (trdErr || !trader) throw new Error("Trader not found");

  const category = requireString(offering.offering_category);
  const traderContext = await resolveGreTraderContext(offering.trader_id);
  const traderSession = await loginToGreForTrader(
    traderContext,
    offeringId,
    actorEmail,
    requireString(payload.greTraderPassword),
  );
  const traderSessionScope = await verifyGreTraderSessionScope(traderSession, traderContext.greTraderId);
  await logGreSyncEvent({
    localOfferingId: offeringId,
    action: "create_solution",
    step: "trader_session_verified",
    httpStatus: 200,
    verificationResult: traderSessionScope,
    actorEmail,
  });
  const governorSession = await loginToGre();
  const genericProductId = parseNumber(payload.generic_product_id, 0);
  const genericApplicationId = parseNumber(payload.generic_application_id, 0);
  const combinedPayload = { ...offering, ...solution };

  let hierarchy: Record<string, unknown>;
  if (genericProductId > 0) {
    let genericProductDetail: Record<string, unknown>;
    try {
      genericProductDetail = await fetchGreGenericProductDetail(String(genericProductId), traderSession);
    } catch (err) {
      throw new Error("Could not fetch GRE product details for the selected value chain: " + (err instanceof Error ? err.message : String(err)));
    }
    const hierarchyLabels = await resolveLocalGreHierarchyLabels(String(genericProductId), String(genericApplicationId || ""));
    const genericProduct = normalizeGreGenericProductReference(genericProductDetail, String(genericProductId), hierarchyLabels.valueChain);
    const greProductCode = String(genericProduct.code || genericProduct.genericProductCode || "");
    const greProductName = extractGreEntityName(genericProduct);
    const varietyList = await fetchGreGenericProductApplications(String(genericProductId), traderSession);
    const selectedVariety = genericApplicationId > 0
      ? varietyList.find((v: Record<string, unknown>) => String(v.id || v.genericProductVarietyId) === String(genericApplicationId))
      : null;
    let resolvedVarietySource: Record<string, unknown> | null = selectedVariety || null;
    if (!resolvedVarietySource) {
      const helper = await resolveGreVarietyId(offering, String(genericProductId), genericApplicationId, traderSession);
      resolvedVarietySource = helper?.variety || (helper ? { id: helper.id, name: buildGreTextList(helper.name) } : null);
    }
    const appName = (resolvedVarietySource ? extractGreEntityName(resolvedVarietySource) : "") || hierarchyLabels.application;
    const appId = String(genericApplicationId || parseNumber(resolvedVarietySource?.id || resolvedVarietySource?.genericProductVarietyId, 0));
    const resolvedVariety = normalizeGreVarietyReference(resolvedVarietySource, appId, appName, greProductCode);
    const primaryTagCodeStr = buildGreTagIdentifierFromCode(greProductCode);
    const primaryVarietyTagCodeStr = appName ? buildGreVarietyTagIdentifier(greProductCode, appName) : "";

    let solutionTagList: Record<string, unknown>[] = [];
    try {
      solutionTagList = await buildGreTagEntriesFromCodes([primaryTagCodeStr, primaryVarietyTagCodeStr].filter(Boolean), traderSession);
    } catch {}

    hierarchy = {
      genericProductId: String(genericProductId),
      primaryApplicationId: appId,
      genericProduct,
      genericProductVariety: resolvedVariety || null,
      solutionTagList,
    };
  } else {
    const userValuechain = requireString(payload.primary_valuechain);
    const userApplication = requireString(payload.primary_application);
    if (userValuechain) combinedPayload.primary_valuechain = userValuechain;
    if (userApplication) combinedPayload.primary_application = userApplication;
    if (!requireString(combinedPayload.primary_valuechain) && !requireString(combinedPayload.primary_application)) {
      const inferredHierarchy = inferGreHierarchyFromLocalSignals(combinedPayload);
      if (inferredHierarchy) {
        combinedPayload.primary_valuechain = inferredHierarchy.primary_valuechain;
        combinedPayload.primary_application = inferredHierarchy.primary_application;
      }
    }
    if (!requireString(combinedPayload.primary_valuechain) && !requireString(combinedPayload.primary_application)) {
      const tags = asStringArray(offering.tags);
      if (tags.length >= 1) combinedPayload.primary_valuechain = tags[0];
      if (tags.length >= 2) combinedPayload.primary_application = tags[1];
      if (!requireString(combinedPayload.primary_application)) combinedPayload.primary_application = tags[0] || offering.offering_name || offering.offering_type;
    }
    try {
      hierarchy = await resolveGreSolutionHierarchy(combinedPayload, traderSession);
    } catch {
      const vcName = requireString(combinedPayload.primary_valuechain);
      const appName = requireString(combinedPayload.primary_application);
      if (!vcName) throw new Error("Primary Value Chain is required. Please select one from the dropdown.");
      const tagCode = `TAG.COMMONS.GRE_VALUE_CHAIN.ENTREPRENEURSHIP.${vcName.toUpperCase().replace(/[^A-Z0-9]+/g, "_")}`;
      let genericProduct: Record<string, unknown> | null = null;
      try {
        const tags = await fetchGreTagsByCodes([tagCode], traderSession);
        const tag = tags.find((t: Record<string, unknown>) => requireString(t.identifier || t.tagCode || t.code) === tagCode);
        if (tag && tag.genericProductId) {
          genericProduct = await fetchGreGenericProductDetail(String(tag.genericProductId), traderSession);
        }
      } catch {}
      if (!genericProduct) {
        throw new Error(`Could not resolve GRE hierarchy for "${vcName}" -> "${appName || "(none)"}".`);
      }
      const greProductId = String(genericProduct.id || genericProduct.genericProductId || "");
      const greProductCode = String(genericProduct.code || genericProduct.genericProductCode || "");
      const primaryTagCodeStr = buildGreTagIdentifierFromCode(greProductCode);
      const primaryVarietyTagCodeStr = buildGreVarietyTagIdentifier(greProductCode, appName);
      if (!greProductId) throw new Error("Could not resolve GRE product ID for the selected value chain.");
      const helper = await resolveGreVarietyId(offering, greProductId, 0, traderSession);
      const firstVariety = helper?.variety || (helper ? { id: helper.id, name: buildGreTextList(helper.name) } : null);
      let solutionTagList: Record<string, unknown>[] = [];
      try {
        solutionTagList = await buildGreTagEntriesFromCodes([tagCode, primaryVarietyTagCodeStr].filter(Boolean), traderSession);
      } catch {}
      hierarchy = {
        genericProductId: greProductId,
        primaryApplicationId: appName,
        genericProduct,
        genericProductVariety: firstVariety || null,
        solutionTagList,
      };
    }
  }
  const offeringType = await resolveGreOfferingTypeAndSubType(combinedPayload, traderSession);

  // Build payloads with audience from raw_payload
  const uploadStoredPayload = getStoredPayloadRecord(offering.raw_payload);
  const uploadAudienceList = asStringArray(uploadStoredPayload.solution_audience || offering.audience);
  const uploadBuilderPayload = {
    ...offering,
    ...solution,
    ...(uploadAudienceList.length ? { solution_audience: uploadAudienceList } : { solution_audience: ["Individuals", "Groups", "SHGs", "Organisations"] }),
    existing_trader_id: String(offering.trader_id),
  };
  let bundle: GrePayloadBundle;
  if (category === "Service offerings") {
    bundle = await buildGreServiceSolutionPayloads(uploadBuilderPayload, hierarchy, offering.trader_id, traderSession);
  } else if (category === "Product offerings") {
    bundle = await buildGreProductSolutionPayloads(uploadBuilderPayload, hierarchy, offering.trader_id, traderSession);
    normalizeGreProductPayloadFromLocalFields(bundle, uploadBuilderPayload);
  } else {
    bundle = await buildGreKnowledgeSolutionPayloads(uploadBuilderPayload, hierarchy, offering.trader_id, traderSession);
    normalizeGreKnowledgePayloadFromLocalFields(bundle, uploadBuilderPayload);
  }
  validateGreSolutionCreateReferences(bundle.solutionCreate, genericApplicationId > 0);

  // Verify acknowledgements match current warnings
  const unacked = bundle.warnings.filter(w => w.resolution === "blocker" || w.resolution === "fallback")
    .filter(w => !isGreWarningAcknowledged(w, acknowledgedWarnings));
  if (unacked.length > 0) {
    throw new Error(`Unacknowledged warnings: ${unacked.map(w => w.field).join(", ")}`);
  }

  // Apply override values for blockers
  const applyOverrides = (obj: Record<string, unknown>, path: string, value: unknown) => {
    const parts = path.split(".");
    let cur: Record<string, unknown> = obj;
    for (let i = 0; i < parts.length - 1; i++) {
      cur = (cur[parts[i]] as Record<string, unknown>) || (cur[parts[i]] = {});
    }
    cur[parts[parts.length - 1]] = value;
  };

  for (const [field, value] of Object.entries(overrideValues)) {
    if (field === "PO_COST") {
      applyOverrides(bundle.productPublish, "customProductDTOS.0.customProductSKUDTOs.0.mrp.value", value);
      applyOverrides(bundle.productPublish, "customProductDTOS.0.customProductSKUDTOs.0.productSkuSpecificationList.1.value", value); // PO_COST spec
    } else if (field === "PO_GRADE_CAPACITY") {
      applyOverrides(bundle.productPublish, "customProductDTOS.0.customProductSKUDTOs.0.productSkuSpecificationList.0.value", value);
    } else if (field === "KO_CONTENT") {
      applyOverrides(bundle.productPublish, "customProductDTOS.0.customProductSKUDTOs.0.productSkuSpecificationList.0.value", value);
    }
  }

  // Dry-run mode: return payload without calling GRE
  if (dryRun) {
    await logGreSyncEvent({ localOfferingId: offeringId, action: "dry_run", step: "dry_run_complete", actorEmail, greIds: { offeringId } });
    return { ok: true, dryRun: true, payload: bundle, message: "Dry-run complete — no GRE calls made" };
  }

  const payloadHash = fingerprint({
    solutionCreate: bundle.solutionCreate,
    productPublish: bundle.productPublish,
    submitReview: bundle.submitReview,
  });
  const { data: existingLink, error: existingLinkError } = await adminClient
    .from("gre_solution_links")
    .select("*")
    .eq("local_offering_id", offeringId)
    .maybeSingle();
  if (existingLinkError) throw new Error(`Could not check GRE sync mapping: ${existingLinkError.message}`);
  let staleSyncedLinkRolledBack = false;
  const resumableQuarantinedSolutionId =
    existingLink?.upload_state === "quarantined" &&
    parseNumber(existingLink.gre_solution_id, 0) &&
    !parseNumber(existingLink.gre_product_id, 0)
      ? parseNumber(existingLink.gre_solution_id, 0)
      : 0;
  if (existingLink?.upload_state === "synced" || existingLink?.upload_state === "update_pending") {
    const grePresence = await verifySyncedGreLinkOnGre(existingLink, governorSession);
    if (grePresence.exists) {
      if (existingLink.upload_state === "update_pending") {
        throw new Error(
          `The previous GRE solution ${requireString(existingLink.gre_solution_id)} still exists. Delete it manually on GRE, then click Resync Edited Solution to GRE again. No duplicate was created.`,
        );
      }
      return { ok: true, dryRun: false, message: "This offering is already synced to GRE.", link: existingLink, grePresence };
    }
    await logGreSyncEvent({
      localOfferingId: offeringId,
      action: "resync_after_edit",
      step: "previous_gre_record_confirmed_absent",
      httpStatus: 200,
      greIds: {
        solutionId: parseNumber(existingLink.gre_solution_id, 0) || null,
        productId: parseNumber(existingLink.gre_product_id, 0) || null,
        skuId: parseNumber(existingLink.gre_sku_id, 0) || null,
        channelProductId: parseNumber(existingLink.gre_channel_product_id, 0) || null,
      },
      verificationResult: grePresence,
      actorEmail,
    });
    await adminClient.from("gre_solution_links").update({
      upload_state: "rolled_back",
      manual_review_reason: `Previous synced GRE record is missing or unpublished on GRE: ${grePresence.reason}`,
      gre_status_summary: {
        stale: true,
        solutionId: grePresence.solutionId,
        solutionStatus: grePresence.solutionStatus || null,
        marketStatus: grePresence.marketStatus || null,
      },
      last_attempted_at: new Date().toISOString(),
      uploaded_by_email: actorEmail,
    }).eq("local_offering_id", offeringId);
    staleSyncedLinkRolledBack = true;
  }
  if (existingLink && existingLink.upload_state !== "rolled_back" && !staleSyncedLinkRolledBack && !resumableQuarantinedSolutionId) {
    throw new Error(`A prior GRE sync attempt is in state "${existingLink.upload_state}". Reconcile it before retrying.`);
  }
  const { error: pendingLinkError } = await adminClient.from("gre_solution_links").upsert({
    local_offering_id: offeringId,
    local_solution_id: offering.solution_id,
    local_submission_id: offering.submission_id,
    local_trader_id: offering.trader_id,
    gre_trader_id: bundle.greTraderId,
    gre_solution_id: resumableQuarantinedSolutionId || null,
    gre_product_id: null,
    gre_sku_id: null,
    gre_channel_product_id: null,
    payload_hash: payloadHash,
    upload_state: resumableQuarantinedSolutionId ? "pending_publish" : "pending_create",
    last_attempted_at: new Date().toISOString(),
    uploaded_by_email: actorEmail,
    manual_review_reason: null,
  }, { onConflict: "local_offering_id" });
  if (pendingLinkError) throw new Error(`Could not create GRE sync mapping: ${pendingLinkError.message}`);

  // ===== REAL EXECUTION (4 stages) =====
  let greSolutionId: number | null = resumableQuarantinedSolutionId || null;
  let greProductId: number | null = null;
  let greSkuId: number | null = null;
  let greChannelProductId: number | null = null;

  try {
    // ---- Stage 1: Create Solution, or resume a prior quarantined draft ----
    if (!greSolutionId) {
      const createPayload = bundle.solutionCreate;
      // Log debug info before create call
      const traderInPayload = createPayload?.traderId;
      const varietyId = createPayload?.solutionDTO?.genericProductVariety?.id;
      const genericProductId = createPayload?.solutionDTO?.genericProduct?.id;
      await logGreSyncEvent({ localOfferingId: offeringId, action: "create_solution", step: "pre_create_debug", httpStatus: 0, errorSanitised: JSON.stringify({ traderId: traderInPayload, varietyId, genericProductId, greTraderId: bundle.greTraderId, tenantId: traderContext.tenantId, profileId: traderContext.profileId, traderSessionIssued: !!traderSession, governorSessionIssued: !!governorSession, category }), actorEmail });
      const { data: createResp } = await requestGreGatewayJson("/commons-market-service/api/v1/tma-channel-solution", "POST", createPayload, traderSession);
      const createRecord = extractGreResponseRecord(createResp);
      greSolutionId = parseNumber(createRecord?.id || (createRecord?.solutionDTO as Record<string, unknown>)?.id, 0);
      if (!greSolutionId) throw new Error("Create solution: no solutionId returned");
      await logGreSyncEvent({ localOfferingId: offeringId, action: "create_solution", step: "create_solution_response", httpStatus: 200, responseFingerprint: fingerprint(createResp), greIds: { solutionId: greSolutionId }, actorEmail });
    } else {
      await logGreSyncEvent({ localOfferingId: offeringId, action: "create_solution", step: "resume_quarantined_solution", httpStatus: 200, greIds: { solutionId: greSolutionId }, actorEmail });
    }

    // Read-back verify
    const { data: verifyCreate } = await requestGreGatewayJson(`/commons-product-service/api/v1/solution/market?marketId=5&solutionId=${greSolutionId}`, "GET", undefined, traderSession);
    if (!verifyCreate || requireString((verifyCreate as Record<string, unknown>).status) !== "SOLUTION_STATUS.DRAFT") {
      throw new Error("Read-back verify failed after create: status not DRAFT");
    }
    await logGreSyncEvent({ localOfferingId: offeringId, action: "create_solution", step: "readback_solution", httpStatus: 200, verificationResult: { stage: "create", expected: "DRAFT", actual: (verifyCreate as Record<string, unknown>).status, passed: true }, actorEmail });

    // Persist mapping immediately
    await adminClient.from("gre_solution_links").upsert({
      local_offering_id: offeringId,
      local_solution_id: offering.solution_id,
      local_submission_id: offering.submission_id,
      local_trader_id: offering.trader_id,
      gre_trader_id: bundle.greTraderId,
      gre_solution_id: greSolutionId,
      upload_state: "pending_verification",
      last_attempted_at: new Date().toISOString(),
      uploaded_by_email: actorEmail,
    }, { onConflict: "local_offering_id" });

    // ---- Stage 2: Publish Product ----
    const publishPayload = { ...bundle.productPublish, solutionId: greSolutionId };
    const { data: publishResp } = await requestGreGatewayJson("/commons-market-service/api/v2/trader-center-product/publish-solution-product", "POST", publishPayload, traderSession);
    const publishRecord = extractGreResponseRecord(publishResp);
    const firstProduct = Array.isArray(publishRecord?.customProductDTOS) ? firstArrayObject(publishRecord.customProductDTOS) : publishRecord?.customProductDTO as Record<string, unknown>;
    const firstSku = firstArrayObject((firstProduct?.customProductSKUDTOs as unknown[]) || []);
    greProductId = parseNumber(firstProduct?.id, 0);
    greSkuId = parseNumber(firstSku?.id, 0);
    greChannelProductId = parseNumber(firstSku?.tmaChannelProductId, 0);
    if (!greProductId || !greSkuId) throw new Error("Publish product: missing IDs");
    await logGreSyncEvent({ localOfferingId: offeringId, action: "publish_product", step: "publish_product_response", httpStatus: 200, responseFingerprint: fingerprint(publishResp), greIds: { productId: greProductId, skuId: greSkuId, channelProductId: greChannelProductId }, actorEmail });

    // Read-back verify
    const { data: verifyPublish } = await requestGreGatewayJson(`/commons-product-service/api/v1/solution/market?marketId=5&solutionId=${greSolutionId}`, "GET", undefined, traderSession);
    const spStatus = requireString(((verifyPublish as Record<string, unknown>)?.solutionProductList?.[0] as Record<string, unknown>)?.status);
    if (spStatus !== "SOLUTION_PRODUCT_STATUS.APPROVED") {
      throw new Error(`Read-back verify failed after publish: solutionProduct status = ${spStatus}`);
    }
    await logGreSyncEvent({ localOfferingId: offeringId, action: "publish_product", step: "readback_solution", httpStatus: 200, verificationResult: { stage: "publish", expected: "APPROVED", actual: spStatus, passed: true }, actorEmail });

    // Update mapping
    await adminClient.from("gre_solution_links").update({
      gre_product_id: greProductId,
      gre_sku_id: greSkuId,
      gre_channel_product_id: greChannelProductId,
      upload_state: "pending_verification",
    }).eq("local_offering_id", offeringId);

    // ---- Stage 3: Submit for Review ----
    const submitPayload = { ...bundle.submitReview, solutionDTO: { ...bundle.submitReview.solutionDTO, id: greSolutionId } };
    const { data: submitResp } = await requestGreGatewayJson("/commons-market-service/api/v1/tma-channel-solution", "POST", submitPayload, traderSession);
    await logGreSyncEvent({ localOfferingId: offeringId, action: "submit_review", step: "submit_review_response", httpStatus: 200, responseFingerprint: fingerprint(submitResp), greIds: { solutionId: greSolutionId }, actorEmail });

    // Verify
    const { data: verifySubmit } = await requestGreGatewayJson(`/commons-product-service/api/v1/solution/market?marketId=5&solutionId=${greSolutionId}`, "GET", undefined, traderSession);
    const submitStatus = requireString((verifySubmit as Record<string, unknown>)?.status);
    if (submitStatus !== "SOLUTION_STATUS.PENDING_REVIEW") {
      throw new Error(`Read-back verify failed after submit: status = ${submitStatus}`);
    }
    await logGreSyncEvent({ localOfferingId: offeringId, action: "submit_review", step: "readback_solution", httpStatus: 200, verificationResult: { stage: "submit", expected: "PENDING_REVIEW", actual: submitStatus, passed: true }, actorEmail });

    // ---- Stage 4: Approve (Governor) ----
    // GET current solution DTO first (GET-then-mutate pattern)
    const { data: currentSolution } = await requestGreGatewayJson(`/commons-product-service/api/v1/solution/market?marketId=5&solutionId=${greSolutionId}`, "GET", undefined, governorSession);
    const approvePayload = buildGreApprovalPayload(currentSolution, bundle.greTraderId, greSolutionId);
    const { data: approveResp } = await requestGreGatewayJson("/commons-market-service/api/v1/tma-channel-solution", "POST", approvePayload, governorSession);
    await logGreSyncEvent({ localOfferingId: offeringId, action: "approve", step: "approve_response", httpStatus: 200, responseFingerprint: fingerprint(approveResp), greIds: { solutionId: greSolutionId }, actorEmail });

    // Verify final state
    const { data: verifyApprove } = await requestGreGatewayJson(`/commons-product-service/api/v1/solution/market?marketId=5&solutionId=${greSolutionId}`, "GET", undefined, governorSession);
    const finalStatus = requireString((verifyApprove as Record<string, unknown>)?.status);
    if (finalStatus !== "SOLUTION_STATUS.PUBLISHED") {
      throw new Error(`Read-back verify failed after approve: status = ${finalStatus}`);
    }
    // Also check the paginated market-governor report.
    const reportRow = await findGreSolutionInGovernorReport(governorSession, greSolutionId);
    const marketStatus = reportRow ? requireString(reportRow.marketSolutionStatus) : "";
    if (marketStatus !== "TMA_CHANNEL_SOLUTION_PUBLISH_STATUS.PUBLISHED") {
      throw new Error(`Report verify failed: marketSolutionStatus = ${marketStatus}`);
    }
    await logGreSyncEvent({ localOfferingId: offeringId, action: "approve", step: "readback_report", httpStatus: 200, verificationResult: { stage: "approve", expected: "PUBLISHED", actual: finalStatus, passed: true }, actorEmail });

    // Finalize mapping
    await adminClient.from("gre_solution_links").update({
      gre_solution_id: greSolutionId,
      gre_product_id: greProductId,
      gre_sku_id: greSkuId,
      gre_channel_product_id: greChannelProductId,
      gre_status_summary: { solution: finalStatus, solutionProduct: "APPROVED", marketSolution: marketStatus },
      upload_state: "synced",
      verified_at: new Date().toISOString(),
      acknowledged_warnings: bundle.warnings,
      payload_hash: payloadHash,
      gre_response_hash: fingerprint(approveResp),
    }).eq("local_offering_id", offeringId);

    return { ok: true, dryRun: false, solutionId: greSolutionId, productId: greProductId, skuId: greSkuId, channelProductId: greChannelProductId, message: "Successfully uploaded to GRE" };

  } catch (error) {
    const msg = error instanceof Error ? error.message : String(error);
    await logGreSyncEvent({
      localOfferingId: offeringId,
      action: "create_solution",
      step: "quarantined_no_automatic_delete",
      httpStatus: 0,
      errorSanitised: msg,
      greIds: {
        solutionId: greSolutionId,
        productId: greProductId,
        skuId: greSkuId,
        channelProductId: greChannelProductId,
      },
      actorEmail,
    });
    await adminClient.from("gre_solution_links").update({
      gre_solution_id: greSolutionId,
      gre_product_id: greProductId,
      gre_sku_id: greSkuId,
      gre_channel_product_id: greChannelProductId,
      upload_state: "quarantined",
      manual_review_reason: msg,
    }).eq("local_offering_id", offeringId);
    await adminClient.from("gre_mis_settings").update({
      value_text: "true",
      value_json: true,
      updated_at: new Date().toISOString(),
      updated_by_email: actorEmail,
    }).eq("key", "solution_sync_circuit_open");
    throw error;
  }
}

async function resumeGreSolutionApproval(payload: Record<string, unknown>, actorEmail: string) {
  const offeringId = requireString(payload.offeringId);
  if (!offeringId) throw new Error("offeringId is required");
  const { data: link, error: linkError } = await adminClient
    .from("gre_solution_links")
    .select("*")
    .eq("local_offering_id", offeringId)
    .single();
  if (linkError || !link) throw new Error("GRE sync mapping was not found.");
  const solutionId = parseNumber(link.gre_solution_id, 0);
  if (!solutionId) throw new Error("The quarantined GRE sync has no solution ID to reconcile.");
  if (link.upload_state !== "quarantined" && link.upload_state !== "pending_verification") {
    throw new Error(`GRE sync cannot be resumed from state "${requireString(link.upload_state)}".`);
  }

  const governorSession = await loginToGre();
  const { data: currentSolution } = await requestGreGatewayJson(
    `/commons-product-service/api/v1/solution/market?marketId=5&solutionId=${solutionId}`,
    "GET",
    undefined,
    governorSession,
  );
  const currentRecord = extractGreEntityRecord(currentSolution);
  const currentStatus = requireString(currentRecord?.status);
  if (currentStatus !== "SOLUTION_STATUS.PENDING_REVIEW" && currentStatus !== "SOLUTION_STATUS.PUBLISHED") {
    throw new Error(`GRE reconciliation expected PENDING_REVIEW or PUBLISHED, found "${currentStatus || "unknown"}".`);
  }

  if (currentStatus !== "SOLUTION_STATUS.PUBLISHED") {
    const approvePayload = buildGreApprovalPayload(currentSolution, requireString(link.gre_trader_id || link.local_trader_id), solutionId);
    const { data: approveResp } = await requestGreGatewayJson(
      "/commons-market-service/api/v1/tma-channel-solution",
      "POST",
      approvePayload,
      governorSession,
    );
    await logGreSyncEvent({
      localOfferingId: offeringId,
      action: "approve",
      step: "reconcile_approve_response",
      httpStatus: 200,
      responseFingerprint: fingerprint(approveResp),
      greIds: { solutionId },
      actorEmail,
    });
  }

  const { data: verifiedSolution } = await requestGreGatewayJson(
    `/commons-product-service/api/v1/solution/market?marketId=5&solutionId=${solutionId}`,
    "GET",
    undefined,
    governorSession,
  );
  const verifiedRecord = extractGreEntityRecord(verifiedSolution);
  const finalStatus = requireString(verifiedRecord?.status);
  if (finalStatus !== "SOLUTION_STATUS.PUBLISHED") {
    throw new Error(`GRE approval reconciliation failed read-back: status = ${finalStatus || "unknown"}`);
  }
  const reportRow = await findGreSolutionInGovernorReport(governorSession, solutionId);
  const marketStatus = reportRow ? requireString(reportRow.marketSolutionStatus) : "";
  if (marketStatus !== "TMA_CHANNEL_SOLUTION_PUBLISH_STATUS.PUBLISHED") {
    throw new Error(`GRE approval reconciliation failed report verification: ${marketStatus || "not found"}`);
  }

  const { error: updateError } = await adminClient.from("gre_solution_links").update({
    upload_state: "synced",
    verified_at: new Date().toISOString(),
    manual_review_reason: null,
    gre_status_summary: {
      solution: finalStatus,
      solutionProduct: "APPROVED",
      marketSolution: marketStatus,
    },
  }).eq("local_offering_id", offeringId);
  if (updateError) throw new Error(`GRE mapping could not be finalized: ${updateError.message}`);
  await adminClient.from("gre_mis_settings").update({
    value_text: "false",
    value_json: false,
    updated_at: new Date().toISOString(),
    updated_by_email: actorEmail,
  }).eq("key", "solution_sync_circuit_open");
  await logGreSyncEvent({
    localOfferingId: offeringId,
    action: "approve",
    step: "reconcile_readback_report",
    httpStatus: 200,
    greIds: { solutionId },
    verificationResult: { expected: "PUBLISHED", actual: finalStatus, marketStatus, passed: true },
    actorEmail,
  });
  return { ok: true, solutionId, status: finalStatus, marketStatus, message: "GRE solution approval reconciled successfully." };
}

// ---- Admin Action: getGreSolutionLinkState ----
async function getGreSolutionLinkState(payload: Record<string, unknown>, actorEmail: string) {
  const { offeringId } = payload as { offeringId: string };
  const { data, error } = await adminClient.from("gre_solution_links").select("*").eq("local_offering_id", offeringId).single();
  if (error && error.code !== "PGRST116") throw new Error(error.message);
  return { ok: true, link: data ?? null };
}

// ---- Admin Action: getGreValueChains ----
async function probeGreTenantLogin(payload: Record<string, unknown>, actorEmail: string) {
  const { loginName, tenantCandidates } = payload as { loginName: string; tenantCandidates: string[] };
  if (!loginName) throw new Error("loginName is required.");
  if (!Array.isArray(tenantCandidates) || tenantCandidates.length === 0) {
    throw new Error("tenantCandidates must be a non-empty array of strings.");
  }
  const results = await probeGreTenantLoginCandidates(loginName, tenantCandidates);
  await logGreSyncEvent({
    localOfferingId: "_debug",
    action: "tenant_login_probe",
    step: "probed",
    httpStatus: 200,
    actorEmail,
    errorSanitised: JSON.stringify({ loginName, results }),
  }).catch(() => {});
  return { ok: true, mode: "register_check", loginName, results };
}

async function getGreValueChains() {
  // Fetch distinct value chain + application combinations in a single query
  const { data: vcData, error: vcErr } = await adminClient
    .from("offerings")
    .select("primary_valuechain_id, primary_valuechain, primary_application_id, primary_application")
    .not("primary_valuechain_id", "is", null)
    .not("primary_valuechain", "is", null)
    .range(0, 1999);
  if (vcErr) throw new Error("DB error: " + vcErr.message);

  const rows = (vcData || []) as Record<string, unknown>[];
  const vcMap = new Map<string, { id: string; applications: Map<string, { id: string; label: string; code: string }>; label: string; code: string }>();

  for (const row of rows) {
    const vcId = String(row.primary_valuechain_id || "").trim();
    const vcName = String(row.primary_valuechain || "").trim();
    const appId = String(row.primary_application_id || "").trim();
    const appName = String(row.primary_application || "").trim();
    if (!vcId || !vcName) continue;

    if (!vcMap.has(vcId)) {
      vcMap.set(vcId, { id: vcId, label: vcName, code: vcName, applications: new Map() });
    }
    if (appId && appName) {
      vcMap.get(vcId)!.applications.set(appId, { id: appId, label: appName, code: appName });
    }
  }

  return {
    ok: true,
    version: "20260718-v9",
    valueChains: Array.from(vcMap.values())
      .sort((a, b) => a.label.localeCompare(b.label))
      .map((vc) => ({
        id: vc.id,
        code: vc.code,
        label: vc.label,
        applications: Array.from(vc.applications.values()).sort((a, b) => a.label.localeCompare(b.label)),
      })),
  };
}

function findGreRefDataOption(
  options: Record<string, unknown>[],
  value: string,
  aliases: string[] = [],
) {
  const normalized = normalizeComparable(value);
  const probes = [normalized, ...aliases.map((alias) => normalizeComparable(alias))].filter(Boolean);
  return options.find((option) => {
    const child = option.child && typeof option.child === "object" ? option.child as Record<string, unknown> : null;
    const names = [
      option?.name,
      option?.code,
      child?.name,
      child?.code,
      ...(Array.isArray(option?.labels) ? option.labels.map((label: { text?: string }) => label?.text || "") : []),
      ...(Array.isArray(child?.labels) ? child.labels.map((label: { text?: string }) => label?.text || "") : []),
    ].map((entry) => normalizeComparable(entry));
    return probes.some((probe) => names.includes(probe));
  }) || null;
}

function buildGreDateString(value: string) {
  const normalized = requireString(value);
  if (!normalized) return null;
  if (/^\d{4}-\d{2}-\d{2}$/.test(normalized)) return `${normalized}T00:00:00.000+05:30`;
  const parsed = new Date(normalized);
  return Number.isNaN(parsed.getTime()) ? null : parsed.toISOString();
}

function normalizeFieldKey(value: unknown) {
  return requireString(value).toLowerCase().replace(/[^a-z0-9]+/g, "");
}

function findGreFieldPath(root: unknown, aliases: string[], depth = 0, path: (string | number)[] = []): (string | number)[] | null {
  if (!root || typeof root !== "object" || depth > 5) return null;
  const normalizedAliases = aliases.map(normalizeFieldKey).filter(Boolean);
  if (Array.isArray(root)) {
    for (let index = 0; index < root.length; index += 1) {
      const nested = findGreFieldPath(root[index], aliases, depth + 1, [...path, index]);
      if (nested) return nested;
    }
    return null;
  }
  const record = root as Record<string, unknown>;
  for (const key of Object.keys(record)) {
    if (normalizedAliases.includes(normalizeFieldKey(key))) return [...path, key];
  }
  for (const key of Object.keys(record)) {
    const nested = findGreFieldPath(record[key], aliases, depth + 1, [...path, key]);
    if (nested) return nested;
  }
  return null;
}

function getPathValue(root: Record<string, unknown>, path: (string | number)[]) {
  return path.reduce((current: unknown, key) => {
    if (!current || typeof current !== "object") return undefined;
    return (current as Record<string | number, unknown>)[key];
  }, root as unknown);
}

function setPathValue(root: Record<string, unknown>, path: (string | number)[], value: unknown) {
  let current: Record<string | number, unknown> | null = root;
  for (let index = 0; index < path.length - 1; index += 1) {
    const key = path[index];
    const next = current?.[key];
    if (!next || typeof next !== "object") return false;
    current = next as Record<string | number, unknown>;
  }
  if (!current) return false;
  current[path[path.length - 1]] = value;
  return true;
}

async function buildGreCompatibleFieldValue(existing: unknown, nextValue: string) {
  const normalized = requireString(nextValue);
  if (!normalized) return null;
  if (existing && typeof existing === "object" && !Array.isArray(existing)) {
    const record = existing as Record<string, unknown>;
    const classCode = requireString(record.classCode);
    if (classCode) {
      const mapped = findGreRefDataOption(await getGreRefData(classCode), normalized);
      if (mapped) return mapped;
    }
    return {
      ...record,
      name: normalized,
      value: normalized,
    };
  }
  return normalized;
}

async function setGreFieldIfPresent(root: Record<string, unknown>, aliases: string[], value: unknown) {
  const normalized = requireString(value);
  if (!normalized) return false;
  const path = findGreFieldPath(root, aliases);
  if (!path) return false;
  const existing = getPathValue(root, path);
  return setPathValue(root, path, await buildGreCompatibleFieldValue(existing, normalized));
}

async function syncApprovedUpdateToGre(requestRow: Record<string, any>) {
  const needId = requireString(requestRow.need_id);
  if (!needId) throw new Error("Need id is required for GRE sync.");

  const { sessionId, data: greRequest } = await fetchGreJson(`/commons-request-management-service/api/v1/request?id=${encodeURIComponent(needId)}`);
  const requestStatusOptions = await getGreRefData("CLASS.REQUEST_STATUS");
  const internalStatusOptions = await getGreRefData("CLASS.REQUEST_INTERNAL_STATUS");
  const demandBroadcastOptions = await getGreRefData("CLASS.DEMAND_BROADCAST_NEEDED");

  const payload = structuredClone(greRequest);
  const curationList = Array.isArray(payload.curationList) ? payload.curationList : [];
  const selectedCurationIndex = selectGreCurationIndex(curationList, requestRow);
  const primaryCuration = curationList[selectedCurationIndex] || {
    requestId: Number(needId),
    curatorUserId: null,
    curatorUserName: null,
    curatedNeedOfServiceSeekers: [],
    demandBroadcastNeed: null,
  };

  const unsupportedFields: string[] = [];

  if (requestRow.proposed_status) {
    const mapped = findGreRefDataOption(requestStatusOptions, requestRow.proposed_status, [
      requestRow.proposed_status === "Accepted" ? "Request Accepted" : "",
      requestRow.proposed_status === "Closed" ? "Request Closed" : "",
      requestRow.proposed_status === "New" ? "Request Submitted" : "",
      requestRow.proposed_status === "In progress" ? "Work in Progress" : "",
    ]);
    if (!mapped) throw new Error(`Could not map GRE request status for "${requestRow.proposed_status}".`);
    payload.status = mapped;
  }

  if (requestRow.proposed_internal_status) {
    const mapped = findGreRefDataOption(internalStatusOptions, requestRow.proposed_internal_status);
    if (!mapped) throw new Error(`Could not map GRE internal status for "${requestRow.proposed_internal_status}".`);
    payload.internalStatus = mapped;
  }

  if (requestRow.proposed_curation_notes) {
    primaryCuration.callDetails = requestRow.proposed_curation_notes;
  }

  if (requestRow.proposed_curation_call_date) {
    primaryCuration.callDate = buildGreDateString(requestRow.proposed_curation_call_date);
  }

  if (Array.isArray(requestRow.proposed_curated_need)) {
    const curatedNeedValues = asStringArray(requestRow.proposed_curated_need);
    if (curatedNeedValues.length) {
      const curatedNeedClass = await getGreRefData("CLASS.CURATED_NEED_OF_SERVICE_SEEKER");
      const curatedCodeMap = new Map<string, Record<string, unknown>>();
      for (const opt of curatedNeedClass as Record<string, unknown>[]) {
        const code = String(opt.code || "");
        const name = String(opt.name || "");
        if (name) curatedCodeMap.set(name.toLowerCase(), opt);
        if (code) {
          const shortCode = code.includes(".") ? code.split(".").pop()?.toLowerCase() || "" : code;
          if (shortCode) curatedCodeMap.set(shortCode, opt);
        }
      }
      primaryCuration.curatedNeedOfServiceSeekers = curatedNeedValues.map((v) => {
        const match = curatedCodeMap.get(v.toLowerCase());
        if (!match) throw new Error(`Curated need "${v}" not found in GRE reference data class CLASS.CURATED_NEED_OF_SERVICE_SEEKER.`);
        return {
          code: String(match.code),
          name: String(match.name),
          classCode: "CLASS.CURATED_NEED_OF_SERVICE_SEEKER",
        };
      });
    } else {
      primaryCuration.curatedNeedOfServiceSeekers = [];
    }
  }

  if (typeof requestRow.proposed_demand_broadcast_needed === "boolean") {
    const mapped = findGreRefDataOption(
      demandBroadcastOptions,
      requestRow.proposed_demand_broadcast_needed ? "Yes" : "No",
    );
    if (!mapped) throw new Error("Could not map GRE demand broadcast option.");
    primaryCuration.demandBroadcastNeed = mapped;
  }

  if (requestRow.proposed_next_action) {
    const synced = await setGreFieldIfPresent(payload, ["nextAction", "next_action", "nextActionStatus"], requestRow.proposed_next_action);
    if (!synced) unsupportedFields.push("next_action");
  }
  const outcomeSyncs: Array<[string, string[], unknown]> = [
    ["funding_mechanism", ["fundingMechanism", "funding_mechanism", "funding", "outcomeFundingMechanism"], requestRow.proposed_funding_mechanism],
    ["seeker_provider_agreement", ["seekerProviderAgreement", "seeker_provider_agreement", "seekerAgreement", "providerAgreement"], requestRow.proposed_seeker_provider_agreement],
    ["solution_deployment_status", ["solutionDeploymentStatus", "solution_deployment_status", "deploymentStatus"], requestRow.proposed_solution_deployment_status],
    ["closure_date", ["closureDate", "closure_date", "closedOn"], buildGreDateString(requireString(requestRow.proposed_closure_date)) || requestRow.proposed_closure_date],
    ["feedback_about_seeker", ["feedbackAboutSeeker", "feedback_about_seeker", "seekerFeedback"], requestRow.proposed_feedback_about_seeker],
    ["feedback_about_provider", ["feedbackAboutProvider", "feedback_about_provider", "providerFeedback"], requestRow.proposed_feedback_about_provider],
  ];
  for (const [fieldName, aliases, value] of outcomeSyncs) {
    if (!requireString(value)) continue;
    const syncedOnRequest = await setGreFieldIfPresent(payload, aliases, value);
    const syncedOnCuration = await setGreFieldIfPresent(primaryCuration, aliases, value);
    if (!syncedOnRequest && !syncedOnCuration) unsupportedFields.push(fieldName);
  }
  if (Number.isInteger(requestRow.proposed_solutions_shared_count)) unsupportedFields.push("solutions_shared_count");
  if (Number.isInteger(requestRow.proposed_invited_providers_count)) unsupportedFields.push("invited_providers_count");

  const nextCurationList = [...curationList];
  nextCurationList[selectedCurationIndex] = primaryCuration;
  payload.curationList = nextCurationList;
  await updateGreRequestJson("/commons-request-management-service/api/v1/request", payload, sessionId);
  const { data: verifiedRequest } = await fetchGreJson(
    `/commons-request-management-service/api/v1/request?id=${encodeURIComponent(needId)}`,
    sessionId,
  );
  const verifiedPayload = (verifiedRequest && typeof verifiedRequest === "object") ? verifiedRequest as Record<string, unknown> : {};
  const verifiedCurationList = Array.isArray(verifiedPayload.curationList) ? verifiedPayload.curationList : [];
  const verifiedPrimaryCuration = findVerifiedGreCurationEntry(
    verifiedCurationList,
    primaryCuration,
    selectedCurationIndex,
    requestRow,
  );

  if (requestRow.proposed_status) {
    const nextCode = requireString(((verifiedPayload.status || {}) as Record<string, unknown>).code);
    const expectedCode = requireString((payload.status || {}).code);
    if (expectedCode && nextCode !== expectedCode) {
      throw new Error(`GRE verification failed for status. Expected ${expectedCode}, found ${nextCode || "blank"}.`);
    }
  }
  if (requestRow.proposed_internal_status) {
    const nextCode = requireString(((verifiedPayload.internalStatus || {}) as Record<string, unknown>).code);
    const expectedCode = requireString((payload.internalStatus || {}).code);
    if (expectedCode && nextCode !== expectedCode) {
      throw new Error(`GRE verification failed for internal status. Expected ${expectedCode}, found ${nextCode || "blank"}.`);
    }
  }
  if (requestRow.proposed_curation_notes) {
    const verifiedNotes = requireString(verifiedPrimaryCuration.callDetails);
    const expectedNotes = requireString(primaryCuration.callDetails);
    const normalizedVerifiedNotes = normalizeComparable(verifiedNotes);
    const normalizedExpectedNotes = normalizeComparable(expectedNotes);
    const notesMatch =
      !normalizedExpectedNotes ||
      normalizedVerifiedNotes === normalizedExpectedNotes ||
      normalizedVerifiedNotes.includes(normalizedExpectedNotes) ||
      normalizedExpectedNotes.includes(normalizedVerifiedNotes);
    if (!notesMatch) {
      throw new Error(
        `GRE verification failed for curation notes. Expected snippet "${expectedNotes.slice(0, 80)}", found "${verifiedNotes.slice(0, 80)}".`,
      );
    }
  }
  if (requestRow.proposed_curation_call_date) {
    const verifiedDate = requireString(verifiedPrimaryCuration.callDate);
    const expectedDate = requireString(primaryCuration.callDate);
    if (expectedDate && verifiedDate !== expectedDate) {
      throw new Error(`GRE verification failed for curation call date. Expected ${expectedDate}, found ${verifiedDate || "blank"}.`);
    }
  }
  if (typeof requestRow.proposed_demand_broadcast_needed === "boolean") {
    const nextCode = requireString((((verifiedPrimaryCuration.demandBroadcastNeed || {}) as Record<string, unknown>).code));
    const expectedCode = requireString((((primaryCuration.demandBroadcastNeed || {}) as Record<string, unknown>).code));
    if (expectedCode && nextCode !== expectedCode) {
      throw new Error(`GRE verification failed for demand broadcast flag. Expected ${expectedCode}, found ${nextCode || "blank"}.`);
    }
  }
  return { ok: true, unsupportedFields };
}

function selectGreCurationIndex(curationList: unknown[], requestRow: Record<string, unknown>) {
  if (!Array.isArray(curationList) || !curationList.length) return 0;
  const wantsNotes = Boolean(requireString(requestRow.proposed_curation_notes));
  const wantsDate = Boolean(requireString(requestRow.proposed_curation_call_date));
  if (wantsNotes || wantsDate) {
    const withExistingDetail = curationList.findIndex((entry) => {
      const row = (entry && typeof entry === "object") ? entry as Record<string, unknown> : {};
      return Boolean(requireString(row.callDetails) || requireString(row.callDate));
    });
    if (withExistingDetail >= 0) return withExistingDetail;
  }
  return 0;
}

function findVerifiedGreCurationEntry(
  curationList: unknown[],
  expectedCuration: Record<string, unknown>,
  selectedCurationIndex: number,
  requestRow: Record<string, unknown>,
) {
  const rows = Array.isArray(curationList)
    ? curationList.map((entry) => (entry && typeof entry === "object") ? entry as Record<string, unknown> : {})
    : [];
  if (!rows.length) return {};

  const selectedRow = rows[selectedCurationIndex] || {};
  const expectedNotes = normalizeComparable(expectedCuration.callDetails);
  const expectedDate = requireString(expectedCuration.callDate);
  const expectedCuratorId = requireString(expectedCuration.curatorUserId);
  const expectedCuratorName = normalizeComparable(expectedCuration.curatorUserName);
  const wantsNotes = Boolean(requireString(requestRow.proposed_curation_notes));
  const wantsDate = Boolean(requireString(requestRow.proposed_curation_call_date));

  const scoreRow = (row: Record<string, unknown>) => {
    let score = 0;
    const rowNotes = normalizeComparable(row.callDetails);
    const rowDate = requireString(row.callDate);
    const rowCuratorId = requireString(row.curatorUserId);
    const rowCuratorName = normalizeComparable(row.curatorUserName);

    if (expectedCuratorId && rowCuratorId === expectedCuratorId) score += 6;
    if (expectedCuratorName && rowCuratorName === expectedCuratorName) score += 3;
    if (wantsDate && expectedDate && rowDate === expectedDate) score += 5;
    if (wantsNotes && expectedNotes) {
      if (rowNotes === expectedNotes) score += 8;
      else if (rowNotes.includes(expectedNotes) || expectedNotes.includes(rowNotes)) score += 4;
    }
    return score;
  };

  const bestRow = rows
    .map((row, index) => ({ row, index, score: scoreRow(row) }))
    .sort((a, b) => b.score - a.score || a.index - b.index)[0];

  if (bestRow && bestRow.score > 0) return bestRow.row;
  return selectedRow;
}

function stableRowSignature(value: unknown) {
  return JSON.stringify(value, Object.keys(value as Record<string, unknown>).sort());
}

const inboundOutcomeSignatureKeys = [
  "funding_mechanism",
  "seeker_provider_agreement",
  "solution_deployment_status",
  "closure_date",
  "feedback_about_seeker",
  "feedback_about_provider",
];

function stableInboundRowSignature(row: Record<string, unknown>) {
  const signatureRow: Record<string, unknown> = { ...row };
  inboundOutcomeSignatureKeys.forEach((key) => {
    const value = signatureRow[key];
    const isEmptyArray = Array.isArray(value) && value.length === 0;
    if (!requireString(value) || isEmptyArray) {
      delete signatureRow[key];
    }
  });
  return stableRowSignature(signatureRow);
}

function buildNeedIntelligencePrompt(need: Record<string, unknown>) {
  return `
Classify this GRE inbound need into structured JSON for matching. Return only valid JSON.

Rules:
- Extract the main thematic or application area as specifically as possible.
- thematic_area must be the real domain or application area, such as dairy, solar street lights, wild mango, goatery, branding, packaging.
- Choose need_kind as one of: product, service, knowledge, finance, mixed.
- Prefer service when the need is asking for implementation support, advisory, handholding, consulting, mentoring, training, deployment support, or operational guidance.
- Prefer product when the need is asking for equipment, machinery, physical units, or installed infrastructure.
- Prefer knowledge when the need is mainly asking for manuals, SOPs, videos, reports, or learning content.
- Use mixed only when the need clearly needs more than one of service/product/knowledge in the same request.
- If need_kind is service, fill service_kind with the specific service type. Otherwise return empty string.
- Pick zero or more 6M labels from exactly: Manpower, Method, Machine, Material, Market, Money.
- keywords should be a concise array of high-value match terms.
- summary should be one short sentence focused on match intent.

Need payload:
${JSON.stringify({
    organization_name: need.organization_name,
    state: need.state,
    district: need.district,
    problem_statement: need.problem_statement,
    curated_need: need.curated_need,
    curation_notes: need.curation_notes,
    funding_mechanism: need.funding_mechanism,
    seeker_provider_agreement: need.seeker_provider_agreement,
    solution_deployment_status: need.solution_deployment_status,
    feedback_about_seeker: need.feedback_about_seeker,
    feedback_about_provider: need.feedback_about_provider,
    solutions_shared_count: need.solutions_shared_count,
  })}

Return JSON with exactly:
{
  "thematic_area": "",
  "application_area": "",
  "need_kind": "",
  "service_kind": "",
  "six_m_signals": [],
  "keywords": [],
  "summary": ""
  }`.trim();
}

function buildOfferingIntelligencePrompt(input: {
  offering: Record<string, unknown>;
  solution: Record<string, unknown> | null;
  trader: Record<string, unknown> | null;
}) {
  return `
Classify this GRE solution offering into structured JSON for matching. Return only valid JSON.

Rules:
- thematic_area must be the real domain or application area, such as dairy, solar street lights, wild mango, goatery, branding, packaging.
- Choose offering_kind as one of: product, service, knowledge, finance, mixed.
- Prefer service when the offering provides implementation support, consulting, mentoring, training, technology transfer, advisory, deployment, or handholding.
- Prefer product when the offering is a physical product, machinery, equipment, raw material, or installed unit.
- Prefer knowledge when the offering is mainly manuals, SOPs, videos, reports, or static knowledge content.
- Use mixed only when the offering genuinely combines more than one kind.
- If offering_kind is service, fill service_kind with the specific service type. Otherwise return empty string.
- Pick zero or more 6M labels from exactly: Manpower, Method, Machine, Material, Market, Money.
- keywords should be a concise array of high-value domain and subdomain terms.
- summary should be one short sentence focused on deployment relevance.

Offering payload:
${JSON.stringify({
    offering_name: input.offering.offering_name,
    offering_group: input.offering.offering_group,
    offering_type: input.offering.offering_type,
    offering_category: input.offering.offering_category,
    primary_application: input.offering.primary_application,
    primary_valuechain: input.offering.primary_valuechain,
    applications: input.offering.applications,
    valuechains: input.offering.valuechains,
    tags: input.offering.tags,
    domain_6m: input.offering.domain_6m,
    about_offering_text: input.offering.about_offering_text,
    about_solution_text: input.solution?.about_solution_text,
    solution_name: input.solution?.solution_name,
    trader_name: input.trader?.organisation_name || input.trader?.trader_name,
  })}

Return JSON with exactly:
{
  "thematic_area": "",
  "application_area": "",
  "offering_kind": "",
  "service_kind": "",
  "six_m_signals": [],
  "keywords": [],
  "summary": ""
}`.trim();
}

function classifyNeedByRules(need: Record<string, unknown>) {
  const curatedNeed = asStringArray(need.curated_need).map((item) => item.toLowerCase());
  const cleanNotes = requireString(need.curation_notes).replace(/\bnull\b/gi, " ");
  const text = [
    requireString(need.problem_statement),
    cleanNotes,
    curatedNeed.join(" "),
  ].join(" | ").toLowerCase();

  const thematicHints = uniqueStrings(
    ruleThemeSignals
      .filter((rule) => rule.patterns.some((pattern) => text.includes(pattern)))
      .map((rule) => rule.label),
  );

  const serviceHints = uniqueStrings(
    ruleServiceKindPatterns
      .filter((rule) => rule.patterns.some((pattern) => text.includes(pattern) || curatedNeed.some((entry) => entry.includes(pattern))))
      .map((rule) => rule.label),
  );

  const rule6M = uniqueStrings(
    [
      text.includes("training") || text.includes("capacity building") ? "Manpower" : "",
      ["consulting", "consultancy", "mentoring", "technology transfer", "manual", "video", "sop", "blog"].some((pattern) => text.includes(pattern)) ? "Method" : "",
      ["machine", "machinery", "plant setup", "street light", "street lights", "equipment"].some((pattern) => text.includes(pattern)) ? "Machine" : "",
      ["raw material", "raw materials", "material supply"].some((pattern) => text.includes(pattern)) ? "Material" : "",
      ["products bought", "market support", "market report", "market reports", "branding", "packaging", "business development"].some((pattern) => text.includes(pattern)) ? "Market" : "",
      ["financial support", "finance", "funding", "investment", "credit", "loan"].some((pattern) => text.includes(pattern)) ? "Money" : "",
    ].filter(Boolean) as string[],
  );

  const ruleNeedKinds = uniqueStrings(
    ruleNeedKindPatterns
      .filter((rule) => rule.patterns.some((pattern) => text.includes(pattern)))
      .map((rule) => rule.label),
  );

  let needKind = ruleNeedKinds.length > 1 ? "mixed" : ruleNeedKinds[0] || "";
  if (serviceHints.length && thematicHints.length && ruleNeedKinds.includes("service")) {
    needKind = "service";
  }
  const serviceKind = needKind === "service" || needKind === "mixed" ? serviceHints[0] || "" : "";
  const domainTokens = uniqueStrings([
    ...extractNeedPriorityPhrases(text),
    ...extractNeedWindowPhrases(text),
    ...tokenizeLooseText(text, 5).filter((token) => !domainStopwords.has(token) && !needTagStopwords.has(token)),
  ]).slice(0, 18);

  return {
    thematicHints,
    serviceHints,
    sixMSignals: rule6M,
    needKind,
    serviceKind,
    keywords: uniqueStrings([...thematicHints, ...domainTokens]).filter((entry) => !isWeakNeedTag(entry)).slice(0, 18),
  };
}

function classifyOfferingByRules(
  offering: Record<string, unknown>,
  solution: Record<string, unknown> | null,
) {
  const text = [
    requireString(offering.offering_name),
    requireString(offering.offering_group),
    requireString(offering.offering_type),
    requireString(offering.offering_category),
    requireString(offering.primary_application),
    requireString(offering.primary_valuechain),
    asStringArray(offering.applications).join(" "),
    asStringArray(offering.valuechains).join(" "),
    asStringArray(offering.tags).join(" "),
    requireString(offering.domain_6m),
    requireString(offering.about_offering_text),
    requireString(solution?.solution_name),
    requireString(solution?.about_solution_text),
  ].join(" | ").toLowerCase();

  const thematicHints = uniqueStrings(
    ruleThemeSignals
      .filter((rule) => rule.patterns.some((pattern) => text.includes(pattern)))
      .map((rule) => rule.label),
  );

  const serviceHints = uniqueStrings(
    ruleServiceKindPatterns
      .filter((rule) => rule.patterns.some((pattern) => text.includes(pattern)))
      .map((rule) => rule.label),
  );

  const offeringGroup = requireString(offering.offering_group).toLowerCase();
  const offeringType = requireString(offering.offering_type).toLowerCase();
  const category = requireString(offering.offering_category).toLowerCase();

  let offeringKind = "";
  if (offeringGroup.includes("service") || category.includes("service")) offeringKind = "service";
  else if (offeringGroup.includes("product") || category.includes("product")) offeringKind = "product";
  else if (offeringGroup.includes("knowledge") || category.includes("knowledge") || ["manual", "video", "sop", "blog"].some((token) => offeringType.includes(token))) offeringKind = "knowledge";
  else {
    const kinds = uniqueStrings(
      ruleNeedKindPatterns
        .filter((rule) => rule.patterns.some((pattern) => text.includes(pattern)))
        .map((rule) => rule.label === "service" ? "service" : rule.label),
    );
    offeringKind = kinds.length > 1 ? "mixed" : kinds[0] || "";
  }

  const rule6M = uniqueStrings(
    [
      ["training", "capacity building"].some((pattern) => text.includes(pattern)) ? "Manpower" : "",
      ["consulting", "consultancy", "mentoring", "technology transfer", "manual", "video", "sop", "blog", "advisory"].some((pattern) => text.includes(pattern)) ? "Method" : "",
      ["machine", "machinery", "equipment", "plant setup", "street light"].some((pattern) => text.includes(pattern)) ? "Machine" : "",
      ["raw material", "material", "supply"].some((pattern) => text.includes(pattern)) ? "Material" : "",
      ["market", "branding", "packaging", "marketplace"].some((pattern) => text.includes(pattern)) ? "Market" : "",
      ["financial", "finance", "funding", "credit", "loan"].some((pattern) => text.includes(pattern)) ? "Money" : "",
    ].filter(Boolean) as string[],
  );

  return {
    thematicHints,
    serviceHints,
    sixMSignals: rule6M,
    offeringKind,
    serviceKind: offeringKind === "service" || offeringKind === "mixed" ? serviceHints[0] || "" : "",
    keywords: uniqueStrings([
      ...thematicHints,
      ...tokenizeLooseText(text, 4).filter((token) => !domainStopwords.has(token)),
    ]).slice(0, 18),
  };
}

function buildNeedTagDraft(input: {
  thematicArea?: unknown;
  problemStatement?: unknown;
  rules: ReturnType<typeof classifyNeedByRules>;
}) {
  const problemStatement = requireString(input.problemStatement);
  const phrases = uniqueStrings([
    ...extractNeedPriorityPhrases(problemStatement),
    ...extractNeedWindowPhrases(problemStatement),
  ]);
  const scopedTokens = tokenizeLooseText(problemStatement, 5)
    .filter((token) => !needTagStopwords.has(token) && !domainStopwords.has(token))
    .filter((token) => !/^\d+$/.test(token))
    .slice(0, 8);
  return uniqueStrings([
    normalizeNeedTag(input.thematicArea),
    ...phrases,
    ...input.rules.thematicHints.map((entry) => normalizeNeedTag(entry)),
    ...input.rules.serviceHints.map((entry) => normalizeNeedTag(entry)),
    ...input.rules.keywords.map((entry) => normalizeNeedTag(entry)),
    ...scopedTokens.map((entry) => normalizeNeedTag(entry)),
  ])
    .filter((entry) => !isWeakNeedTag(entry))
    .slice(0, 12);
}

function extractSolutionPriorityPhrases(value: unknown) {
  const text = requireString(value)
    .toLowerCase()
    .replace(/[\r\n]+/g, " ")
    .replace(/\s+/g, " ");

  const phrases: string[] = [];

  for (const match of text.matchAll(/\b([a-z][a-z\s-]{1,30})\s+processing\b/g)) {
    const phrase = normalizeNeedTag(`${requireString(match[1])} processing`);
    if (!isWeakNeedTag(phrase)) phrases.push(phrase);
  }

  if (/\bvalue added\b|\bvalue addition\b/.test(text)) phrases.push("value addition");
  if (/\bdrying\b/.test(text) && /\bmango|fruit|fruits\b/.test(text)) phrases.push("fruit drying");
  if (/\bachar\b/.test(text)) phrases.push("achar production");
  if (/\bamchur\b/.test(text)) phrases.push("amchur powder");
  if (/\bjuice\b|\bjuices\b/.test(text)) phrases.push("juice processing");
  if (/\bdrying\b|\bpreservation\b|\bpickle\b|\bachar\b|\bamchur\b/.test(text)) phrases.push("food preservation");
  if (/\bmango\b|\bfruit\b|\bfruits\b|\bagricultural\b|\bproduce\b/.test(text)) phrases.push("agricultural products");
  if (/\brural\b|\bvillage\b|\bvillages\b|\bfarmer\b|\bfarmers\b|\bsmallholder\b/.test(text)) phrases.push("rural livelihoods");
  if (/\bsmallholder\b|\bfarmers?\b/.test(text)) phrases.push("smallholder farmers");

  return uniqueStrings(
    phrases
      .map((entry) => normalizeNeedTag(entry))
      .filter((entry) => !isWeakNeedTag(entry)),
  );
}

function buildSolutionTagDraft(input: {
  offeringName?: unknown;
  offeringDescription?: unknown;
  organizationName?: unknown;
  rules: ReturnType<typeof classifyOfferingByRules>;
}) {
  const combined = [
    requireString(input.offeringName),
    requireString(input.offeringDescription),
    requireString(input.organizationName),
  ].filter(Boolean).join(" | ");
  const phrases = extractSolutionPriorityPhrases(combined);
  const scopedTokens = tokenizeLooseText(combined, 5)
    .filter((token) => !domainStopwords.has(token))
    .filter((token) => !/^\d+$/.test(token))
    .slice(0, 6);
  return uniqueStrings([
    ...phrases,
    ...input.rules.thematicHints.map((entry) => normalizeNeedTag(entry)),
    ...input.rules.serviceHints.map((entry) => normalizeNeedTag(entry)),
    ...input.rules.keywords.map((entry) => normalizeNeedTag(entry)),
    ...scopedTokens.map((entry) => normalizeNeedTag(entry)),
  ])
    .filter((entry) => !isWeakNeedTag(entry))
    .slice(0, 12);
}

function validateAiEnrichment(
  need: Record<string, unknown>,
  ai: Record<string, unknown>,
  rules: ReturnType<typeof classifyNeedByRules>,
) {
  const flags: string[] = [];
  const aiThematic = requireString(ai.thematic_area).toLowerCase();
  const aiNeedKind = requireString(ai.need_kind).toLowerCase();
  const aiServiceKind = requireString(ai.service_kind).toLowerCase();
  const aiKeywords = asStringArray(ai.keywords).map((item) => item.toLowerCase());
  const aiSixM = asStringArray(ai.six_m_signals);

  if (!aiThematic) {
    flags.push("missing_thematic_area");
  } else if (genericThematicTerms.has(aiThematic)) {
    flags.push("generic_thematic_area");
  }

  if (!aiNeedKind) {
    flags.push("missing_need_kind");
  }
  if (aiNeedKind !== "service" && aiServiceKind) {
    flags.push("service_kind_without_service_need");
  }
  if (aiNeedKind === "service" && !aiServiceKind) {
    flags.push("missing_service_kind");
  }

  if (rules.sixMSignals.length && !rules.sixMSignals.some((label) => aiSixM.includes(label))) {
    flags.push("six_m_mismatch");
  }
  if (rules.thematicHints.length && aiThematic && !rules.thematicHints.some((hint) => aiThematic.includes(hint) || hint.includes(aiThematic))) {
    flags.push("thematic_mismatch");
  }
  if (rules.keywords.length && !rules.keywords.some((keyword) => aiKeywords.some((item) => item.includes(keyword) || keyword.includes(item)))) {
    flags.push("keyword_mismatch");
  }
  if (!aiKeywords.length) {
    flags.push("missing_keywords");
  }

  let confidence = 94;
  confidence -= flags.length * 14;
  if (rules.thematicHints.length && aiThematic && rules.thematicHints.some((hint) => aiThematic.includes(hint) || hint.includes(aiThematic))) {
    confidence += 6;
  }
  if (rules.sixMSignals.length && rules.sixMSignals.some((label) => aiSixM.includes(label))) {
    confidence += 4;
  }
  confidence = Math.max(0, Math.min(100, confidence));

  return {
    flags: uniqueStrings(flags),
    status: flags.length ? "flagged" : "ready",
    confidence,
  };
}

function getConfiguredAiProviders() {
  return [
    geminiApiKey ? "gemini" : "",
    openRouterApiKey ? "openrouter" : "",
    deepSeekApiKey ? "deepseek" : "",
    openAiApiKey ? "openai" : "",
  ].filter(Boolean);
}

async function callAiJsonForProvider(resolvedProvider: string, prompt: string) {
  if (resolvedProvider === "gemini") {
    if (!geminiApiKey) throw new Error("GEMINI_API_KEY is not configured.");
    const response = await fetch(`https://generativelanguage.googleapis.com/v1beta/models/${defaultGeminiModel}:generateContent?key=${geminiApiKey}`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        contents: [{ parts: [{ text: prompt }] }],
        generationConfig: { responseMimeType: "application/json" },
      }),
    });
    const data = await response.json().catch(() => null);
    const text = data?.candidates?.[0]?.content?.parts?.map((part: { text?: string }) => part.text || "").join("") || "";
    if (!response.ok || !text) throw new Error(data?.error?.message || "Gemini enrichment failed.");
    return JSON.parse(text);
  }

  if (resolvedProvider === "deepseek") {
    if (!deepSeekApiKey) throw new Error("DEEPSEEK_API_KEY is not configured.");
    const response = await fetch("https://api.deepseek.com/chat/completions", {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
        Authorization: `Bearer ${deepSeekApiKey}`,
      },
      body: JSON.stringify({
        model: defaultDeepSeekModel,
        response_format: { type: "json_object" },
        messages: [{ role: "user", content: prompt }],
      }),
    });
    const data = await response.json().catch(() => null);
    const text = data?.choices?.[0]?.message?.content || "";
    if (!response.ok || !text) throw new Error(data?.error?.message || "DeepSeek enrichment failed.");
    return JSON.parse(text);
  }

  if (resolvedProvider === "openai") {
    if (!openAiApiKey) throw new Error("OPENAI_API_KEY is not configured.");
    const response = await fetch("https://api.openai.com/v1/chat/completions", {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
        Authorization: `Bearer ${openAiApiKey}`,
      },
      body: JSON.stringify({
        model: defaultOpenAiModel,
        response_format: { type: "json_object" },
        messages: [{ role: "user", content: prompt }],
      }),
    });
    const data = await response.json().catch(() => null);
    const text = data?.choices?.[0]?.message?.content || "";
    if (!response.ok || !text) throw new Error(data?.error?.message || "OpenAI enrichment failed.");
    return JSON.parse(text);
  }

  if (!openRouterApiKey) throw new Error("OPENROUTER_API_KEY is not configured.");
  const response = await fetch("https://openrouter.ai/api/v1/chat/completions", {
    method: "POST",
    headers: {
      "Content-Type": "application/json",
      Authorization: `Bearer ${openRouterApiKey}`,
      "HTTP-Referer": "https://greenruraleconomy.in",
      "X-Title": "GRE MIS Dashboard",
    },
    body: JSON.stringify({
      model: defaultOpenRouterModel,
      response_format: { type: "json_object" },
      messages: [{ role: "user", content: prompt }],
    }),
  });
  const data = await response.json().catch(() => null);
  const text = data?.choices?.[0]?.message?.content || "";
  if (!response.ok || !text) throw new Error(data?.error?.message || "OpenRouter enrichment failed.");
  return JSON.parse(text);
}

async function callAiJsonWithOrder(order: string[], prompt: string) {
  const configuredProviders = getConfiguredAiProviders();
  const fallbackOrder = [
    ...order.map((item) => item.toLowerCase()).filter((candidate) => configuredProviders.includes(candidate)),
    ...configuredProviders.filter((candidate) => !order.map((item) => item.toLowerCase()).includes(candidate)),
  ];
  if (!fallbackOrder.length) {
    throw new Error("No AI provider is configured. Falling back to rule-based enrichment.");
  }

  let lastError: unknown = null;
  for (const candidate of fallbackOrder) {
    try {
      return await callAiJsonForProvider(candidate, prompt);
    } catch (error) {
      lastError = error;
    }
  }
  throw lastError instanceof Error ? lastError : new Error("No AI provider could complete the request.");
}

async function callAiJson(providerInput: string, prompt: string) {
  const provider = (providerInput || defaultAiProvider || "openrouter").toLowerCase();

  const requestedOrder = provider === "gemini"
    ? ["gemini", "openai", "openrouter", "deepseek"]
    : provider === "deepseek"
      ? ["deepseek", "openrouter", "gemini", "openai"]
      : provider === "openai"
        ? ["openai", "gemini", "openrouter", "deepseek"]
        : ["openrouter", "gemini", "deepseek", "openai"];
  return await callAiJsonWithOrder(requestedOrder, prompt);
}

function isHindiSourceLanguage(value: unknown) {
  return requireString(value).toLowerCase() === "hi";
}

async function translateTextWithLibreTranslate(
  text: string,
  source = "auto",
  target = "en",
) {
  const normalized = requireString(text);
  if (!normalized || source === target) return normalized;

  try {
    const requestBody: Record<string, unknown> = {
      q: normalized,
      source,
      target,
      format: "text",
    };
    if (libreTranslateApiKey) requestBody.api_key = libreTranslateApiKey;

    const response = await fetch(libreTranslateApiUrl, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(requestBody),
    });
    const data = await response.json().catch(() => null);
    if (!response.ok) {
      throw new Error(requireString(data?.error || data?.message) || "LibreTranslate request failed.");
    }
    return requireString(data?.translatedText || normalized);
  } catch (error) {
    console.warn("LibreTranslate failed, using original text:", error instanceof Error ? error.message : String(error));
    return normalized;
  }
}

async function translateStringArrayToEnglish(values: unknown) {
  const normalizedValues = uniqueStrings(asStringArray(values));
  if (!normalizedValues.length) return [];
  const translated = await Promise.all(
    normalizedValues.map((value) => translateTextWithLibreTranslate(value, "hi", "en")),
  );
  return uniqueStrings(translated);
}

async function normalizeSubmissionTranslations(
  submissionType: string,
  input: Record<string, unknown>,
) {
  const payload = { ...input };
  if (!isHindiSourceLanguage(payload.source_language)) return payload;

  if (requireString(payload.organization_name)) {
    payload.original_organization_name_hi = requireString(payload.organization_name);
    payload.organization_name = await translateTextWithLibreTranslate(requireString(payload.organization_name), "hi", "en");
  }

  if (submissionType === "solution") {
    if (requireString(payload.offering_name)) {
      payload.original_offering_name_hi = requireString(payload.offering_name);
      payload.offering_name = await translateTextWithLibreTranslate(requireString(payload.offering_name), "hi", "en");
    }
    const currentSolutionName = requireString(payload.solution_name || payload.offering_name);
    if (currentSolutionName) {
      payload.original_solution_name_hi = requireString(payload.solution_name || "");
      payload.solution_name = await translateTextWithLibreTranslate(currentSolutionName, "hi", "en");
    }
    if (requireString(payload.about_offering_text)) {
      payload.translated_about_offering_text_en = await translateTextWithLibreTranslate(
        requireString(payload.about_offering_text),
        "hi",
        "en",
      );
    }
    if (requireString(payload.about_solution_text)) {
      payload.translated_about_solution_text_en = await translateTextWithLibreTranslate(
        requireString(payload.about_solution_text),
        "hi",
        "en",
      );
    } else if (requireString(payload.translated_about_offering_text_en)) {
      payload.translated_about_solution_text_en = requireString(payload.translated_about_offering_text_en);
    }
    payload.tags = await translateStringArrayToEnglish(payload.tags);
    payload.geographies = await translateStringArrayToEnglish(payload.geographies);
  } else if (submissionType === "need") {
    if (requireString(payload.thematic_area)) {
      payload.original_thematic_area_hi = requireString(payload.thematic_area);
      payload.thematic_area = await translateTextWithLibreTranslate(requireString(payload.thematic_area), "hi", "en");
    }
    if (requireString(payload.problem_statement)) {
      payload.translated_problem_statement_en = await translateTextWithLibreTranslate(
        requireString(payload.problem_statement),
        "hi",
        "en",
      );
    }
    payload.keywords = await translateStringArrayToEnglish(payload.keywords);
    payload.deployment_locations = await translateStringArrayToEnglish(payload.deployment_locations);
  }

  return payload;
}

async function searchLgdGeographies(query: string) {
  const search = requireString(query);
  if (search.length < 2) {
    return { ok: true, suggestions: scoreLgdSuggestion("India", search) > 0 ? ["India"] : [] };
  }
  const lgdBase = "https://grameee.org/api/lgd";
  try {
    const response = await fetch(`${lgdBase}/s.php?q=${encodeURIComponent(search)}`);
    if (!response.ok) {
      console.warn(`Hostinger LGD search returned ${response.status}`);
      return { ok: true, suggestions: [] };
    }
    const data = await response.json() as Array<{ label: string }>;
    const labels = (data || []).map((item) => item.label).filter(Boolean);
    const indiaScore = scoreLgdSuggestion("India", search);
    return {
      ok: true,
      suggestions: uniqueStrings([
        ...(indiaScore > 0 ? ["India"] : []),
        ...labels,
      ]),
    };
  } catch (error) {
    console.warn("Hostinger LGD search error", error);
    return { ok: true, suggestions: [] };
  }
}

async function enrichNeedIntelligence(need: Record<string, unknown>, provider: string) {
  const rules = classifyNeedByRules(need);
  const basePatch = {
    rule_thematic_hints: rules.thematicHints,
    rule_service_hints: rules.serviceHints,
    rule_keywords: rules.keywords,
    rule_6m_signals: rules.sixMSignals,
    rule_need_kind: rules.needKind,
  };
  const nowIso = new Date().toISOString();

  let patch: Record<string, unknown>;
  try {
    const ai = await callAiJson(provider, buildNeedIntelligencePrompt(need));
    const validation = validateAiEnrichment(need, ai, rules);
    patch = {
      ...basePatch,
      ai_thematic_area: requireString(ai.thematic_area),
      ai_application_area: requireString(ai.application_area),
      ai_need_kind: requireString(ai.need_kind),
      ai_service_kind: requireString(ai.service_kind),
      ai_keywords: asStringArray(ai.keywords),
      ai_6m_signals: asStringArray(ai.six_m_signals),
      ai_summary: requireString(ai.summary),
      ai_engine: provider || defaultAiProvider,
      ai_enriched_at: nowIso,
      ai_enrichment_status: validation.status === "ready" ? "ready" : "ready_flagged",
      ai_validation_flags: validation.flags,
      ai_validation_status: validation.status,
      ai_confidence: validation.confidence,
      ai_prompt_version: aiPromptVersion,
      ai_schema_version: aiSchemaVersion,
      ai_payload: ai,
    };
  } catch (error) {
    const fallbackFlags = rules.thematicHints.length || rules.keywords.length ? [] : ["needs_review"];
    patch = {
      ...basePatch,
      ai_thematic_area: rules.thematicHints[0] || "",
      ai_application_area: "",
      ai_need_kind: rules.needKind || "",
      ai_service_kind: rules.serviceHints[0] || "",
      ai_keywords: rules.keywords,
      ai_6m_signals: rules.sixMSignals,
      ai_summary: requireString(need.problem_statement).slice(0, 500),
      ai_engine: "rules_only",
      ai_enriched_at: nowIso,
      ai_enrichment_status: "rules_only",
      ai_validation_flags: fallbackFlags,
      ai_validation_status: fallbackFlags.length ? "flagged" : "ready",
      ai_confidence: rules.thematicHints.length ? 74 : rules.keywords.length ? 61 : 28,
      ai_prompt_version: aiPromptVersion,
      ai_schema_version: aiSchemaVersion,
      ai_payload: {
        mode: "rules_only",
        provider_requested: provider || defaultAiProvider,
        reason: error instanceof Error ? error.message : "AI enrichment unavailable.",
      },
    };
  }

  const { error } = await adminClient.from("gre_mis_needs").update(patch).eq("id", requireString(need.id));
  if (error) throw new Error(error.message);
  return patch;
}

async function enrichOfferingIntelligence(
  offering: Record<string, unknown>,
  solution: Record<string, unknown> | null,
  trader: Record<string, unknown> | null,
  provider: string,
) {
  const rules = classifyOfferingByRules(offering, solution);
  const basePatch = {
    rule_thematic_hints: rules.thematicHints,
    rule_service_hints: rules.serviceHints,
    rule_keywords: rules.keywords,
    rule_6m_signals: rules.sixMSignals,
  };
  const nowIso = new Date().toISOString();

  let patch: Record<string, unknown>;
  try {
    const ai = await callAiJson(provider, buildOfferingIntelligencePrompt({ offering, solution, trader }));
    patch = {
      ...basePatch,
      ai_thematic_area: requireString(ai.thematic_area),
      ai_application_area: requireString(ai.application_area),
      ai_offering_kind: requireString(ai.offering_kind),
      ai_service_kind: requireString(ai.service_kind),
      ai_keywords: asStringArray(ai.keywords),
      ai_6m_signals: asStringArray(ai.six_m_signals),
      ai_summary: requireString(ai.summary),
      ai_engine: provider || defaultAiProvider,
      ai_enriched_at: nowIso,
      ai_enrichment_status: "ready",
      ai_prompt_version: aiPromptVersion,
      ai_schema_version: `${aiSchemaVersion}.offering`,
      ai_payload: ai,
    };
  } catch (error) {
    patch = {
      ...basePatch,
      ai_thematic_area: rules.thematicHints[0] || "",
      ai_application_area: requireString(offering.primary_application) || requireString(offering.primary_valuechain),
      ai_offering_kind: rules.offeringKind || "",
      ai_service_kind: rules.serviceKind,
      ai_keywords: rules.keywords,
      ai_6m_signals: rules.sixMSignals,
      ai_summary: requireString(offering.about_offering_text || solution?.about_solution_text).slice(0, 500),
      ai_engine: "rules_only",
      ai_enriched_at: nowIso,
      ai_enrichment_status: "rules_only",
      ai_prompt_version: aiPromptVersion,
      ai_schema_version: `${aiSchemaVersion}.offering`,
      ai_payload: {
        mode: "rules_only",
        reason: error instanceof Error ? error.message : "AI enrichment unavailable.",
      },
    };
  }

  const { error } = await adminClient.from("offerings").update(patch).eq("offering_id", requireString(offering.offering_id));
  if (error) throw new Error(error.message);
  return patch;
}

async function geocodeNeedLocation(input: {
  organization_name?: string;
  district?: string;
  state?: string;
}) {
  const query = [
    requireString(input.organization_name),
    requireString(input.district),
    requireString(input.state),
    "India",
  ].filter(Boolean).join(", ");

  if (!query) {
    return {
      latitude: null,
      longitude: null,
      geocoded_label: "",
      geocode_status: "location_missing",
    };
  }

  const parseCoordinate = (value: unknown) => {
    if (value === null || value === undefined || value === "") return null;
    const parsed = typeof value === "number" ? value : Number(value);
    return Number.isFinite(parsed) ? parsed : null;
  };

  const fallbackGeocode = async () => {
    const response = await fetch(
      `https://nominatim.openstreetmap.org/search?format=jsonv2&limit=1&q=${encodeURIComponent(query)}`,
      {
        headers: {
          Accept: "application/json",
          "User-Agent": "gre-mis-dashboard/1.0",
        },
      },
    );
    const data = await response.json().catch(() => null);
    if (!response.ok) {
      return {
        latitude: null,
        longitude: null,
        geocoded_label: "",
        geocode_status: "fallback_search_failed",
      };
    }
    const first = Array.isArray(data) ? data[0] : null;
    const latitude = parseCoordinate(first?.lat);
    const longitude = parseCoordinate(first?.lon);
    const label = requireString(first?.display_name || query);
    return {
      latitude,
      longitude,
      geocoded_label: label,
      geocode_status: latitude !== null && longitude !== null ? "ready_fallback" : "fallback_not_found",
    };
  };

  if (!mapplsAccessToken) {
    return await fallbackGeocode();
  }

  const response = await fetch(
    `https://search.mappls.com/search/places/textsearch/json?query=${encodeURIComponent(query)}&region=IND&access_token=${encodeURIComponent(mapplsAccessToken)}`,
  );
  const data = await response.json().catch(() => null);
  if (!response.ok) {
    return await fallbackGeocode();
  }

  const candidates = data?.suggestedLocations || data?.copResults || [];
  const first = Array.isArray(candidates) ? candidates[0] : candidates;
  const latitude = parseCoordinate(first?.latitude);
  const longitude = parseCoordinate(first?.longitude);
  const label = requireString(first?.placeAddress || first?.formattedAddress || query);
  if (latitude === null || longitude === null) {
    return await fallbackGeocode();
  }
  return {
    latitude,
    longitude,
    geocoded_label: label,
    geocode_status: "ready",
  };
}

async function hashToken(token: string) {
  const bytes = new TextEncoder().encode(token);
  const digest = await crypto.subtle.digest("SHA-256", bytes);
  return Array.from(new Uint8Array(digest))
    .map((byte) => byte.toString(16).padStart(2, "0"))
    .join("");
}

function generateToken() {
  const bytes = crypto.getRandomValues(new Uint8Array(32));
  return Array.from(bytes).map((byte) => byte.toString(16).padStart(2, "0")).join("");
}

type GmailMailbox = "default" | "help" | "solution";

function getGmailMailboxConfig(mailbox: GmailMailbox = "default") {
  if (mailbox === "help" && helpGmailRefreshToken) {
    return {
      clientId: helpGmailClientId,
      clientSecret: helpGmailClientSecret,
      refreshToken: helpGmailRefreshToken,
      senderEmail: helpGmailSenderEmail,
    };
  }
  if (mailbox === "solution" && solutionGmailRefreshToken) {
    return {
      clientId: solutionGmailClientId,
      clientSecret: solutionGmailClientSecret,
      refreshToken: solutionGmailRefreshToken,
      senderEmail: solutionGmailSenderEmail,
    };
  }
  return {
    clientId: gmailClientId,
    clientSecret: gmailClientSecret,
    refreshToken: gmailRefreshToken,
    senderEmail: gmailSenderEmail,
  };
}

async function getGmailAccessToken(mailbox: GmailMailbox = "default") {
  const config = getGmailMailboxConfig(mailbox);
  const response = await fetch("https://oauth2.googleapis.com/token", {
    method: "POST",
    headers: { "Content-Type": "application/x-www-form-urlencoded" },
    body: new URLSearchParams({
      client_id: config.clientId,
      client_secret: config.clientSecret,
      refresh_token: config.refreshToken,
      grant_type: "refresh_token",
    }),
  });
  const data = await response.json().catch(() => null);
  if (!response.ok || !data?.access_token) {
    throw new Error(data?.error_description || data?.error || "Could not refresh Gmail access token.");
  }
  return String(data.access_token);
}

function toBase64Url(input: string) {
  return bytesToBase64(new TextEncoder().encode(input)).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/g, "");
}

function wrapBase64Lines(value: string, lineLength = 76) {
  const lines: string[] = [];
  for (let index = 0; index < value.length; index += lineLength) {
    lines.push(value.slice(index, index + lineLength));
  }
  return lines.join("\r\n");
}

function encodeMimeHeader(value: string) {
  const text = requireString(value);
  if (!text) return "";
  if (/^[\x00-\x7F]*$/.test(text)) return text;
  return `=?UTF-8?B?${bytesToBase64(new TextEncoder().encode(text))}?=`;
}

function encodeMimeBody(value: string) {
  return wrapBase64Lines(bytesToBase64(new TextEncoder().encode(value)));
}

async function sendEmail({
  to,
  cc,
  subject,
  body,
  mailbox = "default",
}: {
  to: string;
  cc?: string;
  subject: string;
  body: string;
  mailbox?: GmailMailbox;
}) {
  const config = getGmailMailboxConfig(mailbox);
  const accessToken = await getGmailAccessToken(mailbox);
  const headers = [
    `From: ${config.senderEmail}`,
    `To: ${to}`,
    `Subject: ${encodeMimeHeader(subject)}`,
    "MIME-Version: 1.0",
    "Content-Type: text/plain; charset=UTF-8",
    "Content-Transfer-Encoding: base64",
  ];
  if (cc) headers.splice(2, 0, `Cc: ${cc}`);
  const rawMessage = `${headers.join("\r\n")}\r\n\r\n${encodeMimeBody(body)}`;

  const response = await fetch("https://gmail.googleapis.com/gmail/v1/users/me/messages/send", {
    method: "POST",
    headers: {
      Authorization: `Bearer ${accessToken}`,
      "Content-Type": "application/json",
    },
    body: JSON.stringify({ raw: toBase64Url(rawMessage) }),
  });
  const data = await response.json().catch(() => null);
  if (!response.ok) {
    throw new Error(data?.error?.message || "Gmail send failed.");
  }
  return data;
}

async function sendSolutionSubmissionConfirmationEmail(payload: Record<string, unknown>) {
  if (!solutionGmailRefreshToken) {
    throw new Error("Solution mailbox is not configured yet.");
  }
  const submitterEmail = requireString(payload.submitter_email || payload.submitterEmail).toLowerCase();
  if (!submitterEmail) return { ok: false, reason: "No submitter email provided." };

  const solutionProvider =
    requireString(payload.submitter_name || payload.submitterName) ||
    requireString(payload.contact_person || payload.contactPerson) ||
    "Solution Provider";
  const offeringName = requireString(payload.offering_name || payload.offeringName || payload.solution_name || payload.solutionName) || "your submitted solution";
  const cc = "tanmay@greenruraleconomy.in";
  const subject = `AskGRE solution received for ${offeringName}`;
  const body = [
    `Hello ${solutionProvider},`,
    "",
    `We have received your submitted Solution for ${offeringName}, on the AskGRE platform. This will be validated internally by our team and post validation get uploaded on the platform.`,
    "",
    "Thank you for sharing your Solutions with us and the wider ecosystem.",
    "",
    "Warm Regards,",
    "Team GRE",
  ].join("\n");

  await sendEmail({
    to: submitterEmail,
    cc,
    subject,
    body,
    mailbox: "solution",
  });

  await adminClient.from("gre_mis_email_log").insert({
    recipient_email: submitterEmail,
    cc_email: cc,
    subject,
    body_preview: body.slice(0, 1000),
    sent_by_email: solutionGmailSenderEmail,
  });

  return { ok: true };
}

async function sendNeedSubmissionConfirmationEmail(payload: Record<string, unknown>) {
  if (!helpGmailRefreshToken && !gmailRefreshToken) {
    throw new Error("Help mailbox is not configured yet.");
  }
  const seekerEmail = requireString(payload.seeker_email || payload.seekerEmail).toLowerCase();
  if (!seekerEmail) return { ok: false, reason: "No seeker email provided." };

  const seekerName = [
    payload.contact_person,
    payload.contactPerson,
    payload.contact_name,
    payload.contactName,
    payload.seeker_name,
    payload.seekerName,
    payload.submitter_name,
    payload.submitterName,
    payload.organization_name,
    payload.organizationName,
  ]
    .map((value) => requireString(value))
    .find(Boolean) || "Solution Seeker";
  const salutation = `Hello ${seekerName},`;
  const allowBroadcast = parseBoolean(payload.demand_broadcast_needed) ?? false;
  const broadcastLine = allowBroadcast ? "have" : "have not";
  const cc = ["help@greenruraleconomy.in", "tanmay@greenruraleconomy.in"].join(", ");
  const subject = "We have received your help request on AskGRE";
  const body = [
    salutation,
    "",
    "We have received your help request at our end and will shortly review it.",
    "",
    "Once we are able to understand the need, we will set up a call with you",
    "to fine tune the requirements and suggest possible solution providers",
    "for your need.",
    "",
    "In case we are unable to find one in our current network, we will also",
    "broadcast these needs to the wider ecosystem, if you so permit.",
    "",
    `We have noted that you ${broadcastLine} given us permission to broadcast this need`,
    "to the wider ecosystem.",
    "",
    "We thank you for reaching out to us.",
    "",
    "Regards,",
    "Team GRE",
  ].join("\n");
  await sendEmail({
    to: seekerEmail,
    cc,
    subject,
    body,
    mailbox: "help",
  });

  await adminClient.from("gre_mis_email_log").insert({
    recipient_email: seekerEmail,
    cc_email: cc,
    subject,
    body_preview: body.slice(0, 1000),
    sent_by_email: helpGmailRefreshToken ? helpGmailSenderEmail : gmailSenderEmail,
  });

  return { ok: true };
}

async function createUserSession(userId: string) {
  const token = generateToken();
  const tokenHash = await hashToken(token);
  const expiresAt = new Date(Date.now() + 1000 * 60 * 60 * 12).toISOString();

  const { error } = await adminClient.from("gre_mis_web_sessions").insert({
    user_id: userId,
    token_hash: tokenHash,
    expires_at: expiresAt,
  });
  if (error) throw new Error(error.message);

  return { token, expiresAt };
}

async function createLegacyAdminSession(username: string) {
  const token = generateToken();
  const tokenHash = await hashToken(token);
  const expiresAt = new Date(Date.now() + 1000 * 60 * 60 * 12).toISOString();

  const { error } = await adminClient.from("gre_mis_admin_web_sessions").insert({
    username,
    token_hash: tokenHash,
    expires_at: expiresAt,
  });
  if (error) throw new Error(error.message);
  return { token, expiresAt, username };
}

async function validateUserSession(token: string) {
  const normalized = requireString(token);
  if (!normalized) return null;
  const tokenHash = await hashToken(normalized);
  const { data, error } = await adminClient
    .from("gre_mis_web_sessions")
    .select("id, user_id, expires_at, last_used_at, gre_mis_users!inner(id, username, email, first_name, full_name, phone, role, is_active, must_change_password)")
    .eq("token_hash", tokenHash)
    .maybeSingle();

  if (error || !data) return null;

  if (new Date(data.expires_at).getTime() <= Date.now()) {
    await adminClient.from("gre_mis_web_sessions").delete().eq("id", data.id);
    return null;
  }

  // Avoid making parallel Management Desk reads contend on one session row.
  // Touching last_used_at once every ten minutes is sufficient for activity
  // tracking and removes a write from the normal read-only request path.
  const lastUsedAt = new Date(requireString(data.last_used_at)).getTime();
  const touchCutoff = Date.now() - 10 * 60 * 1000;
  if (!Number.isFinite(lastUsedAt) || lastUsedAt < touchCutoff) {
    await adminClient
      .from("gre_mis_web_sessions")
      .update({ last_used_at: new Date().toISOString() })
      .eq("id", data.id)
      .lt("last_used_at", new Date(touchCutoff).toISOString());
  }

  const userRow = Array.isArray(data.gre_mis_users) ? data.gre_mis_users[0] : data.gre_mis_users;
  if (!userRow?.is_active) return null;
  return {
    id: data.id,
    user_id: data.user_id,
    expires_at: data.expires_at,
    user: userRow,
  };
}

async function validateLegacyAdminSession(token: string) {
  const normalized = requireString(token);
  if (!normalized) return null;
  const tokenHash = await hashToken(normalized);
  const { data, error } = await adminClient
    .from("gre_mis_admin_web_sessions")
    .select("id, username, expires_at, last_used_at")
    .eq("token_hash", tokenHash)
    .maybeSingle();
  if (error || !data) return null;
  if (new Date(data.expires_at).getTime() <= Date.now()) {
    await adminClient.from("gre_mis_admin_web_sessions").delete().eq("id", data.id);
    return null;
  }
  const lastUsedAt = new Date(requireString(data.last_used_at)).getTime();
  const touchCutoff = Date.now() - 10 * 60 * 1000;
  if (!Number.isFinite(lastUsedAt) || lastUsedAt < touchCutoff) {
    await adminClient
      .from("gre_mis_admin_web_sessions")
      .update({ last_used_at: new Date().toISOString() })
      .eq("id", data.id)
      .lt("last_used_at", new Date(touchCutoff).toISOString());
  }
  return data;
}

async function requireUserSession(req: Request, bodyToken?: string) {
  const token =
    requireString(req.headers.get("x-gre-user-session")) ||
    requireString(req.headers.get("x-gre-admin-session")) ||
    requireString(bodyToken);
  const session = await validateUserSession(token);
  if (!session) throw new Error("Login required.");
  return { session, user: session.user, token };
}

async function requireUserSessionFromRequest(req: Request, payload: Record<string, unknown>, bodyToken?: string) {
  try {
    return await requireUserSession(req, bodyToken);
  } catch (sessionError) {
    const accessToken = requireString(payload.grameeeAccessToken);
    if (!accessToken) throw sessionError;
    const bridge = await bridgeGrameeeSession(accessToken);
    return await requireUserSession(req, requireString(bridge.token));
  }
}

function assertRoles(
  userCtx: { user: { role?: string } },
  roles: string[],
  message = "You do not have permission for this action.",
) {
  if (!roles.includes(requireString(userCtx.user.role))) {
    throw new Error(message);
  }
}

async function requireAdminSession(req: Request, bodyToken?: string) {
  const token =
    requireString(req.headers.get("x-gre-admin-session")) ||
    requireString(req.headers.get("x-gre-user-session")) ||
    requireString(bodyToken);
  try {
    const userCtx = await requireUserSession(req, bodyToken);
    assertRoles(userCtx, ["admin", "moderator"], "Admin or moderator login required.");
    return {
      ...userCtx,
      admin: {
        email: userCtx.user.email,
        display_name: userCtx.user.full_name || userCtx.user.first_name || userCtx.user.username,
      },
    };
  } catch {
    const legacySession = await validateLegacyAdminSession(token);
    if (!legacySession) throw new Error("Admin login required.");
    const { data: adminRow, error } = await adminClient
      .from("gre_mis_admins")
      .select("email, display_name")
      .limit(1)
      .maybeSingle();
    if (error || !adminRow) throw new Error("Admin record not found.");
    return {
      session: legacySession,
      user: { id: "", username: legacySession.username, email: adminRow.email, role: "admin" },
      admin: adminRow,
      token,
    };
  }
}

async function requireAdminSessionFromRequest(req: Request, payload: Record<string, unknown>, bodyToken?: string) {
  try {
    return await requireAdminSession(req, bodyToken);
  } catch (sessionError) {
    const accessToken = requireString(payload.grameeeAccessToken);
    if (!accessToken) throw sessionError;
    const bridge = await bridgeGrameeeSession(accessToken);
    const userCtx = await requireUserSession(req, requireString(bridge.token));
    assertRoles(userCtx, ["admin", "moderator"], "Admin or moderator login required.");
    return {
      ...userCtx,
      admin: {
        email: userCtx.user.email,
        display_name: userCtx.user.full_name || userCtx.user.first_name || userCtx.user.username,
      },
    };
  }
}

async function verifyUserPassword(identifier: string, password: string) {
  const { data, error } = await adminClient.rpc("gre_mis_user_password_matches", {
    p_identifier: identifier,
    p_password: password,
  });
  if (error) throw new Error(`Password verification failed: ${error.message}`);
  return Boolean(data);
}

async function verifyLegacyAdminPassword(username: string, password: string) {
  const { data, error } = await adminClient.rpc("grameee_admin_password_matches", {
    p_username: username,
    p_password: password,
  });
  if (error) throw new Error(`Admin password verification failed: ${error.message}`);
  return Boolean(data);
}

async function bridgeGrameeeSession(grameeeAccessToken: string) {
  const normalizedToken = requireString(grameeeAccessToken);
  if (!normalizedToken) {
    throw new Error("GramEEE login is required.");
  }

  const authUser = await resolveGrameeeAuthUser(normalizedToken);
  if (!authUser) {
    throw new Error("Your GramEEE login could not be verified. Please sign in again.");
  }

  const appMetadata = (authUser.app_metadata || {}) as Record<string, unknown>;
  const userMetadata = (authUser.user_metadata || {}) as Record<string, unknown>;
  const role = requireString(appMetadata.grameee_role).toLowerCase();
  const email = requireString(authUser.email).toLowerCase();
  const username = requireString(userMetadata.username).toLowerCase();
  if (!email) {
    throw new Error("Your GramEEE login is missing an email address.");
  }

  const hasGlobalGreAccess = ["admin", "moderator", "curator"].includes(role);
  if (!hasGlobalGreAccess) {
    const { data: organisationMembership, error: membershipError } = await adminClient
      .from("gre_mis_organisation_memberships")
      .select("id")
      .eq("user_email", email)
      .eq("status", "approved")
      .limit(1)
      .maybeSingle();
    if (membershipError) throw new Error(membershipError.message);
    if (!organisationMembership?.id) {
      throw new Error("This GramEEE login does not currently have GRE or approved organisation access.");
    }
  }

  const rawFullName = requireString(userMetadata.full_name) || username || email;
  const fullName = email === "tanmay@greenruraleconomy.in" && /admin/i.test(rawFullName)
    ? "Tanmay Mukherji"
    : rawFullName;
  const firstName = requireString(userMetadata.first_name) || fullName.split(/\s+/)[0] || fullName;
  const phone = requireString(userMetadata.phone);
  const syncedAt = new Date().toISOString();

  const { data: existingUser, error: existingError } = await adminClient
    .from("gre_mis_users")
    .select("id, username, email, first_name, full_name, phone, role, is_active, must_change_password")
    .or(`email.eq.${email},username.eq.${username || email}`)
    .limit(1)
    .maybeSingle();
  if (existingError) throw new Error(existingError.message);

  let greUser: Record<string, unknown> | null = existingUser as Record<string, unknown> | null;

  if (greUser) {
    const existingMisRole = requireString(greUser.role).toLowerCase();
    const effectiveRole = ["admin", "moderator", "curator", "user"].includes(existingMisRole)
      ? existingMisRole
      : role;
    const { data: updatedUser, error: updateError } = await adminClient
      .from("gre_mis_users")
      .update({
        username: username || requireString(greUser.username) || email,
        email,
        first_name: firstName,
        full_name: fullName,
        phone: phone || null,
        is_active: true,
        updated_at: syncedAt,
      })
      .eq("id", requireString(greUser.id))
      .select("id, username, email, first_name, full_name, phone, role, is_active, must_change_password")
      .single();
    if (updateError || !updatedUser) throw new Error(updateError?.message || "GRE MIS user could not be updated.");
    greUser = {
      ...(updatedUser as Record<string, unknown>),
      role: effectiveRole,
    };
  } else {
    const { data: insertedUser, error: insertError } = await adminClient
      .from("gre_mis_users")
      .insert({
        username: username || email,
        email,
        first_name: firstName,
        full_name: fullName,
        phone: phone || null,
        role,
        is_active: true,
        must_change_password: false,
        password_hash: "placeholder",
      })
      .select("id, username, email, first_name, full_name, phone, role, is_active, must_change_password")
      .single();
    if (insertError || !insertedUser) throw new Error(insertError?.message || "GRE MIS user could not be created.");
    greUser = insertedUser as Record<string, unknown>;
  }

  const artifactRole = requireString(greUser.role).toLowerCase() || role;
  await syncRoleArtifactsForUser(greUser, artifactRole, "GRE MIS access refreshed from GramEEE session without changing the MIS role.");

  const session = await createUserSession(requireString(greUser.id));
  await adminClient
    .from("gre_mis_users")
    .update({ last_login_at: syncedAt })
    .eq("id", requireString(greUser.id));

  const { data: refreshedUser, error: refreshedError } = await adminClient
    .from("gre_mis_users")
    .select("id, username, email, first_name, full_name, phone, role, is_active, must_change_password")
    .eq("id", requireString(greUser.id))
    .single();
  if (refreshedError || !refreshedUser) throw new Error(refreshedError?.message || "GRE MIS user could not be refreshed.");

  return {
    ok: true,
    bridged: true,
    ...session,
    user: refreshedUser,
  };
}

async function ensureAdminUserFromLegacyPassword(password: string) {
  const { data: existingUser, error: existingError } = await adminClient
    .from("gre_mis_users")
    .select("id, username, email")
    .eq("username", "admin")
    .maybeSingle();
  if (existingError) throw new Error(existingError.message);

  let userId = existingUser?.id || null;
  if (!userId) {
    const { data: insertedUser, error: insertError } = await adminClient
      .from("gre_mis_users")
      .insert({
        username: "admin",
        first_name: "Tanmay",
        full_name: "Tanmay Mukherji",
        email: "tanmay@greenruraleconomy.in",
        role: "admin",
        is_active: true,
        must_change_password: false,
        password_hash: "placeholder",
      })
      .select("id")
      .single();
    if (insertError) throw new Error(insertError.message);
    userId = insertedUser.id;
  }

  const { error: passwordError } = await adminClient.rpc("gre_mis_user_set_password", {
    p_user_id: userId,
    p_password: password,
    p_must_change_password: false,
  });
  if (passwordError) throw new Error(passwordError.message);

  await adminClient
    .from("gre_mis_users")
    .update({
      first_name: "Tanmay",
      full_name: "Tanmay Mukherji",
      email: "tanmay@greenruraleconomy.in",
      role: "admin",
      is_active: true,
      updated_at: new Date().toISOString(),
    })
    .eq("id", userId);

  const { data: refreshedUser, error: refreshedError } = await adminClient
    .from("gre_mis_users")
    .select("id, username, email, first_name, full_name, phone, role, is_active, must_change_password")
    .eq("id", userId)
    .single();
  if (refreshedError || !refreshedUser) throw new Error(refreshedError?.message || "Admin user could not be refreshed.");
  return refreshedUser;
}

async function userLogin(identifier: string, password: string, requiredRole?: string) {
  if (!password) throw new Error("Password is required.");
  const normalizedIdentifier = requireString(identifier).toLowerCase();
  if (!normalizedIdentifier) throw new Error("Username or email is required.");
  let valid = await verifyUserPassword(normalizedIdentifier, password);
  let usedLegacyAdminFallback = false;
  if (!valid && normalizedIdentifier === "admin") {
    const legacyValid = await verifyLegacyAdminPassword("admin", password).catch(() => false);
    if (legacyValid) {
      await ensureAdminUserFromLegacyPassword(password);
      valid = true;
      usedLegacyAdminFallback = true;
    }
  }
  if (!valid) throw new Error("Incorrect username or password.");

  const { data: user, error } = await adminClient
    .from("gre_mis_users")
    .select("id, username, email, first_name, full_name, phone, role, is_active, must_change_password")
    .or(`username.eq.${normalizedIdentifier},email.eq.${normalizedIdentifier}`)
    .maybeSingle();
  if (error || !user) throw new Error(error?.message || "User record not found.");
  if (!user.is_active) throw new Error("This account is inactive.");
  if (requiredRole && user.role !== requiredRole) throw new Error(`${requiredRole} access is required.`);

  const session = await createUserSession(user.id);
  await adminClient.from("gre_mis_users").update({ last_login_at: new Date().toISOString() }).eq("id", user.id);
  return { ok: true, ...session, user, usedLegacyAdminFallback };
}

async function userLogout(token: string) {
  const normalized = requireString(token);
  if (!normalized) return { ok: true };
  const tokenHash = await hashToken(normalized);
  await adminClient.from("gre_mis_web_sessions").delete().eq("token_hash", tokenHash);
  return { ok: true };
}

async function adminLogin(username: string, password: string) {
  try {
    const result = await userLogin(requireString(username) || "admin", password, "admin");
    return {
      ok: true,
      token: result.token,
      expiresAt: result.expiresAt,
      username: result.user.username,
    };
  } catch (error) {
    const normalizedUsername = requireString(username) || "admin";
    const valid = await verifyLegacyAdminPassword(normalizedUsername, password);
    if (!valid) throw error instanceof Error ? error : new Error("Incorrect admin password.");
    return { ok: true, ...(await createLegacyAdminSession(normalizedUsername)) };
  }
}

async function adminLogout(token: string) {
  await userLogout(token);
  const normalized = requireString(token);
  if (normalized) {
    const tokenHash = await hashToken(normalized);
    await adminClient.from("gre_mis_admin_web_sessions").delete().eq("token_hash", tokenHash);
  }
  return { ok: true };
}

function isGreNeedsExtendedColumnError(error: unknown) {
  const message = [
    error instanceof Error ? error.message : "",
    typeof error === "object" && error ? requireString((error as Record<string, unknown>).message) : "",
    typeof error === "object" && error ? requireString((error as Record<string, unknown>).details) : "",
    typeof error === "object" && error ? requireString((error as Record<string, unknown>).hint) : "",
    String(error || ""),
  ].join(" ");
  return [
    "deployment_locations",
    "submitted_keywords",
    "submitted_thematic_area",
    "submitted_offering_category",
    "submitted_offering_type",
  ].some((column) => message.includes(`'${column}'`) || message.includes(`"${column}"`));
}

async function getAdminSnapshot() {
  const localNeedsQuery = async () => {
    return adminClient
      .from("gre_mis_needs")
      .select("*")
      .eq("approval_status", "approved")
      .eq("source_kind", "shared_form_submission")
      .order("requested_on", { ascending: false })
      .limit(500);
  };

  const [pendingNeeds, pendingUpdates, aiReviewNeeds, users, pendingFormSubmissions, approvedNeedSubmissions, localSolutions, localNeeds] = await Promise.allSettled([
    adminClient
      .from("gre_mis_needs")
      .select("id, organization_name, state, district, status, internal_status, requested_on, curator_id, problem_statement, source_kind")
      .eq("approval_status", "pending_admin")
      .order("requested_on", { ascending: false }),
    adminClient
      .from("gre_mis_update_requests")
      .select("*")
      .eq("approval_status", "pending")
      .order("created_at", { ascending: false }),
    adminClient
      .from("gre_mis_needs")
      .select("id, organization_name, state, district, problem_statement, curation_notes, curated_need, ai_thematic_area, ai_application_area, ai_need_kind, ai_service_kind, ai_keywords, ai_6m_signals, ai_validation_status, ai_validation_flags, ai_confidence, ai_enrichment_status, ai_engine, ai_enriched_at, rule_thematic_hints, rule_6m_signals, override_thematic_area, override_application_area, override_need_kind, override_service_kind, override_keywords, override_6m_signals, override_summary, override_source, override_conflict_note, override_updated_at, source_kind")
      .eq("approval_status", "approved")
      .or("ai_validation_status.is.null,ai_validation_status.eq.flagged,ai_enrichment_status.is.null")
      .order("updated_at", { ascending: false })
      .limit(60),
    adminClient
      .from("gre_mis_users")
      .select("id, username, first_name, full_name, email, phone, role, is_active, must_change_password, last_login_at, created_at, gre_user_id, gre_login_name, gre_sync_status, gre_sync_message, gre_synced_at, gre_pending_role, gre_activation_mod_key, gre_activation_requested_at")
      .order("role", { ascending: true })
      .order("first_name", { ascending: true }),
    adminClient
      .from("gre_mis_form_submissions")
      .select("*")
      .or("approval_status.eq.pending_admin,approval_status.is.null")
      .order("created_at", { ascending: false }),
    adminClient
      .from("gre_mis_form_submissions")
      .select("id, target_need_id, organization_name, payload")
      .eq("submission_type", "need")
      .eq("approval_status", "approved")
      .not("target_need_id", "is", null)
      .order("reviewed_at", { ascending: false })
      .limit(500),
    adminClient
      .from("offerings")
      .select(`
        offering_id,
        solution_id,
        trader_id,
        publish_status,
        offering_name,
        offering_category,
        offering_group,
        offering_type,
        tags,
        languages,
        geographies,
        about_offering_text,
        contact_details,
        raw_payload,
        trainer_name,
        trainer_email,
        trainer_phone,
        trainer_details_text,
        duration,
        prerequisites,
        location_availability,
        service_cost,
        product_cost,
        lead_time,
        support_details,
        support_post_service,
        support_post_service_cost,
        delivery_mode,
        certification_offered,
        cost_remarks,
        grade_capacity,
        service_brochure_url,
        product_brochure_url,
        knowledge_content_url,
        updated_at,
        solution:solutions (
          solution_id,
          solution_name,
          about_solution_text,
          solution_image_url
        ),
        trader:traders (
          trader_id,
          trader_name,
          organisation_name,
          email,
          mobile,
          poc_name,
          association_status
        )
      `)
      .eq("publish_status", "MIS Published")
      .like("offering_id", "MIS-OFFERING-%")
      .order("updated_at", { ascending: false })
      .limit(500),
    localNeedsQuery(),
  ]);

  const pendingNeedsResult = pendingNeeds.status === "fulfilled" && !pendingNeeds.value.error ? pendingNeeds.value.data || [] : [];
  const pendingUpdatesResult = pendingUpdates.status === "fulfilled" && !pendingUpdates.value.error ? pendingUpdates.value.data || [] : [];
  const aiReviewNeedsResult = aiReviewNeeds.status === "fulfilled" && !aiReviewNeeds.value.error ? aiReviewNeeds.value.data || [] : [];
  const usersResult = users.status === "fulfilled" && !users.value.error ? users.value.data || [] : [];
  const pendingFormSubmissionsResult = pendingFormSubmissions.status === "fulfilled" && !pendingFormSubmissions.value.error ? pendingFormSubmissions.value.data || [] : [];
  const approvedNeedSubmissionsResult = approvedNeedSubmissions.status === "fulfilled" && !approvedNeedSubmissions.value.error ? approvedNeedSubmissions.value.data || [] : [];
  const localSolutionsResult = localSolutions.status === "fulfilled" && !localSolutions.value.error ? localSolutions.value.data || [] : [];
  const localNeedsResult = localNeeds.status === "fulfilled" && !localNeeds.value.error ? localNeeds.value.data || [] : [];
  const approvedNeedSubmissionMap = new Map(
    approvedNeedSubmissionsResult
      .map((row) => {
        const record = row as Record<string, unknown>;
        const targetNeedId = requireString(record.target_need_id);
        if (!targetNeedId) return null;
        return [targetNeedId, record] as const;
      })
      .filter(Boolean) as readonly (readonly [string, Record<string, unknown>])[],
  );
  const hydratedLocalNeeds = localNeedsResult.map((row) => {
    const needRecord = { ...(row as Record<string, unknown>) };
    const linkedSubmission = approvedNeedSubmissionMap.get(requireString(needRecord.id));
    const payload = linkedSubmission?.payload && typeof linkedSubmission.payload === "object"
      ? linkedSubmission.payload as Record<string, unknown>
      : {};
    if (!requireString(needRecord.organization_name)) needRecord.organization_name = requireString(linkedSubmission?.organization_name || payload.organization_name);
    if (!requireString(needRecord.contact_person)) {
      needRecord.contact_person = requireString(payload.contact_person || payload.contact_name || payload.submitter_name);
    }
    if (!requireString(needRecord.seeker_email)) {
      needRecord.seeker_email = requireString(payload.seeker_email || payload.contact_email || payload.submitter_email).toLowerCase();
    }
    if (!requireString(needRecord.seeker_phone)) {
      needRecord.seeker_phone = requireString(payload.seeker_phone || payload.contact_phone || payload.submitter_phone);
    }
    if (!Array.isArray(needRecord.deployment_locations) || !needRecord.deployment_locations.length) {
      needRecord.deployment_locations = uniqueStrings(asStringArray(payload.deployment_locations));
    }
    if (!Array.isArray(needRecord.submitted_keywords) || !needRecord.submitted_keywords.length) {
      needRecord.submitted_keywords = uniqueStrings(asStringArray(payload.keywords));
    }
    if (!requireString(needRecord.submitted_thematic_area)) {
      needRecord.submitted_thematic_area = requireString(payload.thematic_area) || null;
    }
    if (!requireString(needRecord.submitted_offering_category)) {
      needRecord.submitted_offering_category = requireString(payload.offering_category) || null;
    }
    if (!requireString(needRecord.submitted_offering_type)) {
      needRecord.submitted_offering_type = requireString(payload.offering_type) || null;
    }
    return needRecord;
  });
  // Keep the dashboard snapshot as a pure read path.
  // GRE reconciliation and role sync belong on the explicit refresh action,
  // not on the page-load snapshot that powers Management Desk.
  const reconciledUsers = usersResult as Record<string, unknown>[];

  let greMailTemplates;
  try {
    greMailTemplates = await getGreMailTemplates();
  } catch (error) {
    console.error("GRE mail template load failed during admin snapshot", error);
    greMailTemplates = {
      providerIntroTemplate: DEFAULT_PROVIDER_INTRO_TEMPLATE,
      curatorForwardTemplate: DEFAULT_CURATOR_FORWARD_TEMPLATE,
      solutionSeekerTemplate: DEFAULT_SOLUTION_SEEKER_TEMPLATE,
      needSeekerTemplate: DEFAULT_NEED_SEEKER_TEMPLATE,
      inboundAutoSyncEnabled: true,
      lshContactEmails: ["subekkumar@pradan.net"],
      lshHelpCcEmails: ["help@greenruraleconomy.in"],
      lshRequestSupportTemplate: DEFAULT_LSH_MANAGEMENT_SETTINGS.requestSupportDraft,
      lshEmailProviderTemplate: DEFAULT_LSH_MANAGEMENT_SETTINGS.emailProviderDraft,
    };
  }

  let impactAuditLogs;
  try {
    impactAuditLogs = await getImpactAuditLogs();
  } catch (error) {
    console.error("Impact audit log load failed during admin snapshot", error);
    impactAuditLogs = { viewLogs: [], emailLogs: [] };
  }

  return {
    ok: true,
    pendingNeeds: pendingNeedsResult,
    pendingUpdates: pendingUpdatesResult,
    aiReviewNeeds: aiReviewNeedsResult.filter((row) => {
      const record = row as Record<string, unknown>;
      return requireString(record.source_kind) !== "shared_form_submission" && !requireString(record.id).startsWith("FORM-");
    }),
    users: reconciledUsers,
    mailTemplates: greMailTemplates,
    impactAuditLogs,
    pendingFormSubmissions: pendingFormSubmissionsResult,
    localSolutions: localSolutionsResult,
    localNeeds: hydratedLocalNeeds.filter((row) => {
      const record = row as Record<string, unknown>;
      return requireString(record.approval_status) === "approved"
        && (requireString(record.source_kind) === "shared_form_submission" || requireString(record.id).startsWith("FORM-"));
    }),
  };
}

async function getAdminUsersSnapshot() {
  const { data, error } = await adminClient
    .from("gre_mis_users")
    .select("id, username, first_name, full_name, email, phone, role, is_active, must_change_password, last_login_at, created_at, gre_user_id, gre_login_name, gre_sync_status, gre_sync_message, gre_synced_at, gre_pending_role, gre_activation_mod_key, gre_activation_requested_at")
    .order("role", { ascending: true })
    .order("first_name", { ascending: true });
  if (error) throw new Error(error.message);
  return { ok: true, users: data || [] };
}

async function getAdminMailImpactSnapshot() {
  let greMailTemplates;
  try {
    greMailTemplates = await getGreMailTemplates();
  } catch (error) {
    console.error("GRE mail template load failed during mail/impact snapshot", error);
    greMailTemplates = {
      providerIntroTemplate: DEFAULT_PROVIDER_INTRO_TEMPLATE,
      curatorForwardTemplate: DEFAULT_CURATOR_FORWARD_TEMPLATE,
      solutionSeekerTemplate: DEFAULT_SOLUTION_SEEKER_TEMPLATE,
      needSeekerTemplate: DEFAULT_NEED_SEEKER_TEMPLATE,
      inboundAutoSyncEnabled: true,
      lshContactEmails: ["subekkumar@pradan.net"],
      lshHelpCcEmails: ["help@greenruraleconomy.in"],
      lshRequestSupportTemplate: DEFAULT_LSH_MANAGEMENT_SETTINGS.requestSupportDraft,
      lshEmailProviderTemplate: DEFAULT_LSH_MANAGEMENT_SETTINGS.emailProviderDraft,
    };
  }

  let impactAuditLogs;
  try {
    impactAuditLogs = await getImpactAuditLogs();
  } catch (error) {
    console.error("Impact audit log load failed during mail/impact snapshot", error);
    impactAuditLogs = { viewLogs: [], emailLogs: [] };
  }

  return {
    ok: true,
    mailTemplates: greMailTemplates,
    impactAuditLogs,
  };
}

async function getAdminDataSyncSnapshot() {
  const { data, error } = await adminClient
    .from("gre_mis_needs")
    .select("id, organization_name, state, district, problem_statement, curation_notes, curated_need, ai_thematic_area, ai_application_area, ai_need_kind, ai_service_kind, ai_keywords, ai_6m_signals, ai_validation_status, ai_validation_flags, ai_confidence, ai_enrichment_status, ai_engine, ai_enriched_at, rule_thematic_hints, rule_6m_signals, override_thematic_area, override_application_area, override_need_kind, override_service_kind, override_keywords, override_6m_signals, override_summary, override_source, override_conflict_note, override_updated_at, source_kind")
    .eq("approval_status", "approved")
    .or("ai_validation_status.is.null,ai_validation_status.eq.flagged,ai_enrichment_status.is.null")
    .order("updated_at", { ascending: false })
    .limit(60);
  if (error) throw new Error(error.message);
  const templates = await getGreMailTemplates().catch(() => ({ inboundAutoSyncEnabled: true }));
  return {
    ok: true,
    aiReviewNeeds: (data || []).filter((row) => {
      const record = row as Record<string, unknown>;
      return requireString(record.source_kind) !== "shared_form_submission" && !requireString(record.id).startsWith("FORM-");
    }),
    inboundAutoSyncEnabled: typeof templates.inboundAutoSyncEnabled === "boolean" ? templates.inboundAutoSyncEnabled : true,
  };
}

async function getAdminApprovalsSnapshot() {
  const [pendingNeeds, pendingUpdates, pendingFormSubmissions] = await Promise.all([
    adminClient
      .from("gre_mis_needs")
      .select("id, organization_name, state, district, status, internal_status, requested_on, curator_id, problem_statement, source_kind")
      .eq("approval_status", "pending_admin")
      .order("requested_on", { ascending: false }),
    adminClient
      .from("gre_mis_update_requests")
      .select("*")
      .eq("approval_status", "pending")
      .order("created_at", { ascending: false }),
    adminClient
      .from("gre_mis_form_submissions")
      .select("id, submission_type, organization_name, source_mode, existing_trader_name, gre_sync_status, submitter_name, submitter_email, payload")
      .or("approval_status.eq.pending_admin,approval_status.is.null")
      .order("created_at", { ascending: false }),
  ]);
  if (pendingNeeds.error) throw new Error(pendingNeeds.error.message);
  if (pendingUpdates.error) throw new Error(pendingUpdates.error.message);
  if (pendingFormSubmissions.error) throw new Error(pendingFormSubmissions.error.message);
  return {
    ok: true,
    pendingNeeds: pendingNeeds.data || [],
    pendingUpdates: pendingUpdates.data || [],
    pendingFormSubmissions: pendingFormSubmissions.data || [],
  };
}

async function getAdminAtlasSnapshot() {
  const { data, error } = await adminClient
    .from("atlas_contributions")
    .select("*")
    .order("created_at", { ascending: false })
    .limit(1000);
  if (error) throw new Error(error.message);
  return { ok: true, contributions: data || [] };
}

function atlasReviewText(
  value: unknown,
  field: string,
  options: { min?: number; max: number; required?: boolean },
) {
  const text = requireString(value);
  if (options.required && !text) throw new Error(`${field} is required.`);
  if (text && options.min && text.length < options.min) {
    throw new Error(`${field} must contain at least ${options.min} characters.`);
  }
  if (text.length > options.max) throw new Error(`${field} must not exceed ${options.max} characters.`);
  return text;
}

async function reviewAtlasContribution(
  contributionId: string,
  decision: string,
  update: Record<string, unknown>,
  reviewNote: string,
  actor: { id: string; email: string },
) {
  const normalizedDecision = requireString(decision).toLowerCase();
  if (!["save_review", "approve", "decline"].includes(normalizedDecision)) {
    throw new Error("Invalid Atlas review decision.");
  }
  const normalizedId = requireString(contributionId);
  if (!/^[0-9a-f]{8}-[0-9a-f]{4}-[1-5][0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/i.test(normalizedId)) {
    throw new Error("A valid Atlas contribution is required.");
  }

  const { data: existing, error: existingError } = await adminClient
    .from("atlas_contributions")
    .select("*")
    .eq("id", normalizedId)
    .single();
  if (existingError || !existing) throw new Error(existingError?.message || "Atlas contribution not found.");

  const now = new Date().toISOString();
  const nextStatus = normalizedDecision === "approve"
    ? "validated"
    : normalizedDecision === "decline"
    ? "declined"
    : "needs_review";
  const actorId = /^[0-9a-f]{8}-[0-9a-f]{4}-[1-5][0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/i.test(actor.id)
    ? actor.id
    : null;
  const patch: Record<string, unknown> = {
    region_id: atlasReviewText(update.region_id, "Region", { max: 120, required: true }),
    section_id: atlasReviewText(update.section_id, "Section", { max: 120, required: true }),
    title: atlasReviewText(update.title, "Title", { min: 3, max: 180, required: true }),
    content: atlasReviewText(update.content, "Contribution", { min: 10, max: 10000, required: true }),
    place_name: atlasReviewText(update.place_name, "Place", { max: 200 }),
    contribution_type: atlasReviewText(update.contribution_type, "Evidence classification", { min: 2, max: 100, required: true }),
    source_reference: atlasReviewText(update.source_reference, "Source", { max: 1000 }),
    contributor_name: atlasReviewText(update.contributor_name, "Contributor name", { max: 160 }),
    contributor_organization: atlasReviewText(update.contributor_organization, "Contributor organisation", { max: 200 }),
    validation_status: nextStatus,
    validation_note: atlasReviewText(reviewNote, "Review note", { max: 2000 }),
    validated_at: normalizedDecision === "approve" ? now : null,
    validated_by: normalizedDecision === "approve" ? actorId : null,
    updated_at: now,
  };

  const { data: updated, error: updateError } = await adminClient
    .from("atlas_contributions")
    .update(patch)
    .eq("id", normalizedId)
    .select("*")
    .single();
  if (updateError || !updated) throw new Error(updateError?.message || "Atlas contribution could not be updated.");

  const { error: auditError } = await adminClient
    .from("atlas_contribution_moderation_events")
    .insert({
      contribution_id: normalizedId,
      action: normalizedDecision,
      actor_id: actorId,
      actor_email: requireString(actor.email).toLowerCase() || null,
      review_note: patch.validation_note,
      before_data: existing,
      after_data: updated,
    });
  if (auditError) throw new Error(`Atlas moderation audit failed: ${auditError.message}`);
  return { ok: true, contribution: updated };
}

async function getAdminLocalSolutionsSnapshot() {
  const [{ data, error }, { data: syncLinks, error: syncLinksError }] = await Promise.all([
    adminClient
      .from("offerings")
      .select(`
      offering_id,
      solution_id,
      trader_id,
      publish_status,
      offering_name,
      offering_category,
      offering_group,
      offering_type,
      tags,
      languages,
      geographies,
      about_offering_text,
      updated_at,
      solution:solutions (
        solution_id,
        solution_name
      ),
      trader:traders (
        trader_id,
        trader_name,
        organisation_name
      )
    `)
      .eq("publish_status", "MIS Published")
      .like("offering_id", "MIS-OFFERING-%")
      .order("updated_at", { ascending: false })
      .limit(500),
    adminClient
      .from("gre_solution_links")
      .select("local_offering_id, upload_state, gre_solution_id, verified_at, manual_review_reason")
      .in("upload_state", ["synced", "update_pending", "quarantined", "pending_create", "pending_publish", "pending_verification", "rolled_back"]),
  ]);
  if (error) throw new Error(error.message);
  if (syncLinksError) throw new Error(syncLinksError.message);
  const syncByOffering = new Map(
    (syncLinks || []).map((link) => [requireString(link.local_offering_id), link]),
  );
  const localSolutions = (data || []).map((offering) => ({
    ...offering,
    gre_sync: syncByOffering.get(requireString(offering.offering_id)) || null,
  }));
  return { ok: true, localSolutions };
}

async function getAdminLocalNeedsSnapshot() {
  const [localNeeds, approvedNeedSubmissions] = await Promise.all([
    adminClient
      .from("gre_mis_needs")
      .select("*")
      .eq("approval_status", "approved")
      .eq("source_kind", "shared_form_submission")
      .order("requested_on", { ascending: false })
      .limit(500),
    adminClient
      .from("gre_mis_form_submissions")
      .select("id, target_need_id, organization_name, payload")
      .eq("submission_type", "need")
      .eq("approval_status", "approved")
      .not("target_need_id", "is", null)
      .order("reviewed_at", { ascending: false })
      .limit(500),
  ]);
  if (localNeeds.error) throw new Error(localNeeds.error.message);
  if (approvedNeedSubmissions.error) throw new Error(approvedNeedSubmissions.error.message);

  const approvedNeedSubmissionMap = new Map(
    (approvedNeedSubmissions.data || [])
      .map((row) => {
        const record = row as Record<string, unknown>;
        const targetNeedId = requireString(record.target_need_id);
        if (!targetNeedId) return null;
        return [targetNeedId, record] as const;
      })
      .filter(Boolean) as readonly (readonly [string, Record<string, unknown>])[],
  );

  const hydratedLocalNeeds = (localNeeds.data || []).map((row) => {
    const needRecord = { ...(row as Record<string, unknown>) };
    const linkedSubmission = approvedNeedSubmissionMap.get(requireString(needRecord.id));
    const payload = linkedSubmission?.payload && typeof linkedSubmission.payload === "object"
      ? linkedSubmission.payload as Record<string, unknown>
      : {};
    if (!requireString(needRecord.organization_name)) needRecord.organization_name = requireString(linkedSubmission?.organization_name || payload.organization_name);
    if (!requireString(needRecord.contact_person)) {
      needRecord.contact_person = requireString(payload.contact_person || payload.contact_name || payload.submitter_name);
    }
    if (!requireString(needRecord.seeker_email)) {
      needRecord.seeker_email = requireString(payload.seeker_email || payload.contact_email || payload.submitter_email).toLowerCase();
    }
    if (!requireString(needRecord.seeker_phone)) {
      needRecord.seeker_phone = requireString(payload.seeker_phone || payload.contact_phone || payload.submitter_phone);
    }
    if (!Array.isArray(needRecord.deployment_locations) || !needRecord.deployment_locations.length) {
      needRecord.deployment_locations = uniqueStrings(asStringArray(payload.deployment_locations));
    }
    if (!Array.isArray(needRecord.submitted_keywords) || !needRecord.submitted_keywords.length) {
      needRecord.submitted_keywords = uniqueStrings(asStringArray(payload.keywords));
    }
    if (!requireString(needRecord.submitted_thematic_area)) {
      needRecord.submitted_thematic_area = requireString(payload.thematic_area) || null;
    }
    if (!requireString(needRecord.submitted_offering_category)) {
      needRecord.submitted_offering_category = requireString(payload.offering_category) || null;
    }
    if (!requireString(needRecord.submitted_offering_type)) {
      needRecord.submitted_offering_type = requireString(payload.offering_type) || null;
    }
    return needRecord;
  });

  return {
    ok: true,
    localNeeds: hydratedLocalNeeds.filter((row) => {
      const record = row as Record<string, unknown>;
      return requireString(record.approval_status) === "approved"
        && (requireString(record.source_kind) === "shared_form_submission" || requireString(record.id).startsWith("FORM-"));
    }),
  };
}

async function refreshUserDirectory() {
  const { data: users, error } = await adminClient
    .from("gre_mis_users")
    .select("id, username, first_name, full_name, email, phone, role, is_active, must_change_password, last_login_at, created_at, gre_user_id, gre_login_name, gre_sync_status, gre_sync_message, gre_synced_at, gre_pending_role, gre_activation_mod_key, gre_activation_requested_at")
    .order("role", { ascending: true })
    .order("first_name", { ascending: true });
  if (error) throw new Error(error.message);
  const greProfiles = await fetchGreTenantUsers(true);
  const usersWithGreSeed = await ensureMissingGreDirectoryUsers((users || []) as Record<string, unknown>[], greProfiles);
  const reconciledUsers = await reconcileGreUserMappings(usersWithGreSeed);
  for (const refreshedUser of reconciledUsers) {
    const primaryRole = requireString(refreshedUser.role).toLowerCase() || "user";
    const greRoles = requireString((refreshedUser as Record<string, unknown>).__gre_roles)
      .split(",")
      .map((role) => role.trim().toLowerCase())
      .filter(Boolean);
    const syncMessage = requireString(refreshedUser.gre_sync_message) || "Role refreshed from GRE.";
    await syncRoleArtifactsForUser(refreshedUser, primaryRole, syncMessage);
    if (primaryRole !== "curator" && greRoles.includes("curator")) {
      await syncCanonicalCuratorRowForUser(
        refreshedUser,
        greRoles.includes("admin")
          ? "GRE refresh confirmed combined admin and curator access; curator allocations kept active."
          : syncMessage,
      );
    }
  }
  return {
    ok: true,
    users: reconciledUsers,
    message: "User roles and contact details refreshed from GRE.",
  };
}

async function registerUser(payload: Record<string, unknown>) {
  const firstName = requireString(payload.firstName);
  const fullName = requireString(payload.fullName) || firstName;
  const email = requireString(payload.email).toLowerCase();
  const phone = requireString(payload.phone);
  const password = requireString(payload.password);
  const usernameSource = requireString(payload.username) || firstName || email.split("@")[0];
  const username = usernameSource.toLowerCase().replace(/[^a-z0-9._-]/g, "");
  if (!firstName || !email || !password) throw new Error("Name, email, and password are required.");
  if (password.length < 8) throw new Error("Password must be at least 8 characters.");

  const { data: userId, error } = await adminClient.rpc("gre_mis_register_user", {
    p_username: username,
    p_first_name: firstName,
    p_full_name: fullName,
    p_email: email,
    p_phone: phone || null,
    p_password: password,
  });
  if (error) {
    const message = error.message.toLowerCase().includes("duplicate")
      ? "An account with this username or email already exists."
      : error.message;
    throw new Error(message);
  }
  return { ok: true, userId };
}

async function requestPasswordReset(email: string) {
  const normalizedEmail = requireString(email).toLowerCase();
  if (!normalizedEmail) throw new Error("Email is required.");
  const { data: user, error } = await adminClient
    .from("gre_mis_users")
    .select("id, first_name, email")
    .eq("email", normalizedEmail)
    .maybeSingle();
  if (error) throw new Error(error.message);
  if (!user) return { ok: true, message: "If the email exists, a reset code has been sent." };

  const code = String(Math.floor(100000 + Math.random() * 900000));
  const codeHash = await hashToken(code);
  const expiresAt = new Date(Date.now() + 1000 * 60 * 20).toISOString();

  await adminClient
    .from("gre_mis_password_reset_requests")
    .delete()
    .eq("email", normalizedEmail)
    .is("used_at", null);

  const { error: insertError } = await adminClient.from("gre_mis_password_reset_requests").insert({
    user_id: user.id,
    email: normalizedEmail,
    code_hash: codeHash,
    expires_at: expiresAt,
  });
  if (insertError) throw new Error(insertError.message);

  await sendEmail({
    to: normalizedEmail,
    subject: "GRE MIS password reset code",
    body: [
      `Hello ${user.first_name || "there"},`,
      "",
      `Your GRE MIS password reset code is: ${code}`,
      "This code will expire in 20 minutes.",
      "",
      "Regards,",
      "Green Rural Economy",
    ].join("\n"),
  });
  return { ok: true, message: "If the email exists, a reset code has been sent." };
}

async function resetPassword(email: string, code: string, newPassword: string) {
  const normalizedEmail = requireString(email).toLowerCase();
  const normalizedCode = requireString(code);
  if (!normalizedEmail || !normalizedCode || !newPassword) throw new Error("Email, code, and new password are required.");
  if (newPassword.length < 8) throw new Error("Password must be at least 8 characters.");

  const codeHash = await hashToken(normalizedCode);
  const { data: requestRow, error } = await adminClient
    .from("gre_mis_password_reset_requests")
    .select("id, user_id, expires_at, used_at")
    .eq("email", normalizedEmail)
    .eq("code_hash", codeHash)
    .is("used_at", null)
    .order("created_at", { ascending: false })
    .maybeSingle();
  if (error || !requestRow) throw new Error("Invalid or expired reset code.");
  if (new Date(requestRow.expires_at).getTime() <= Date.now()) {
    throw new Error("Reset code has expired.");
  }

  const { error: passwordError } = await adminClient.rpc("gre_mis_user_set_password", {
    p_user_id: requestRow.user_id,
    p_password: newPassword,
    p_must_change_password: false,
  });
  if (passwordError) throw new Error(passwordError.message);

  await adminClient
    .from("gre_mis_password_reset_requests")
    .update({ used_at: new Date().toISOString() })
    .eq("id", requestRow.id);

  return { ok: true };
}

async function changePassword(userCtx: { user: Record<string, unknown> }, currentPassword: string, newPassword: string) {
  if (!currentPassword || !newPassword) throw new Error("Current and new passwords are required.");
  if (newPassword.length < 8) throw new Error("Password must be at least 8 characters.");
  const identifier = requireString(userCtx.user.email) || requireString(userCtx.user.username);
  const valid = await verifyUserPassword(identifier, currentPassword);
  if (!valid) throw new Error("Current password is incorrect.");
  const { error } = await adminClient.rpc("gre_mis_user_set_password", {
    p_user_id: requireString(userCtx.user.id),
    p_password: newPassword,
    p_must_change_password: false,
  });
  if (error) throw new Error(error.message);
  return { ok: true };
}

async function syncCanonicalCuratorRowForUser(user: Record<string, unknown>, syncMessage: string) {
  const syncedAt = new Date().toISOString();
  const email = requireString(user.email).toLowerCase();
  const userId = requireString(user.id);
  const fullName = requireString(user.full_name) || requireString(user.first_name) || requireString(user.username);
  const firstName = requireString(user.first_name) || fullName.split(" ")[0] || fullName;

  const { data: curatorRows, error: curatorFetchError } = await adminClient
    .from("gre_mis_curators")
    .select("id, user_id, email, display_name, is_active, created_at, updated_at")
    .or(`user_id.eq.${userId},email.eq.${email}`);
  if (curatorFetchError) throw new Error(curatorFetchError.message);

  const rows = Array.isArray(curatorRows) ? curatorRows : [];
  const rowIds = rows.map((row) => requireString(row.id)).filter(Boolean);
  const needCounts = new Map<string, number>();

  if (rowIds.length) {
    const { data: linkedNeeds, error: needLinkError } = await adminClient
      .from("gre_mis_needs")
      .select("curator_id")
      .in("curator_id", rowIds);
    if (needLinkError) throw new Error(needLinkError.message);
    for (const linkedNeed of linkedNeeds || []) {
      const curatorId = requireString(linkedNeed.curator_id);
      if (!curatorId) continue;
      needCounts.set(curatorId, (needCounts.get(curatorId) || 0) + 1);
    }
  }

  const rankedRows = [...rows].sort((left, right) => {
    const leftMatch = requireString(left.email).toLowerCase() === email;
    const rightMatch = requireString(right.email).toLowerCase() === email;
    if (leftMatch !== rightMatch) return leftMatch ? -1 : 1;
    const leftCount = needCounts.get(requireString(left.id)) || 0;
    const rightCount = needCounts.get(requireString(right.id)) || 0;
    if (leftCount !== rightCount) return rightCount - leftCount;
    return new Date(requireString(left.created_at) || 0).getTime() - new Date(requireString(right.created_at) || 0).getTime();
  });

  const preferredRow = rankedRows[0] || null;
  const duplicateIds = rankedRows
    .slice(1)
    .map((row) => requireString(row.id))
    .filter(Boolean);

  if (duplicateIds.length) {
    const { error: duplicateError } = await adminClient
      .from("gre_mis_curators")
      .update({
        is_active: false,
        gre_sync_status: "synced",
        gre_sync_message: "Duplicate curator row archived during GRE sync reconciliation.",
        gre_synced_at: syncedAt,
        updated_at: syncedAt,
      })
      .in("id", duplicateIds);
    if (duplicateError) throw new Error(duplicateError.message);
  }

  if (preferredRow) {
    const { error: updateError } = await adminClient
      .from("gre_mis_curators")
      .update({
        user_id: userId,
        display_name: fullName,
        first_name: firstName,
        email,
        phone: user.phone,
        is_active: true,
        gre_sync_status: "synced",
        gre_sync_message: syncMessage,
        gre_synced_at: syncedAt,
        updated_at: syncedAt,
      })
      .eq("id", requireString(preferredRow.id));
    if (updateError) throw new Error(updateError.message);
    return requireString(preferredRow.id);
  }

  const { data: upsertedRow, error: upsertError } = await adminClient
    .from("gre_mis_curators")
    .upsert({
      user_id: userId,
      display_name: fullName,
      first_name: firstName,
      email,
      phone: user.phone,
      is_active: true,
      gre_sync_status: "synced",
      gre_sync_message: syncMessage,
      gre_synced_at: syncedAt,
      updated_at: new Date().toISOString(),
    }, { onConflict: "email" })
    .select("id")
    .single();
  if (upsertError) throw new Error(upsertError.message);
  return requireString(upsertedRow?.id);
}

async function persistMisRoleState(user: Record<string, unknown>, targetRole: string, greUserId: number | null, greLoginName: string, syncMessage: string) {
  const syncedAt = new Date().toISOString();
  const { error: userUpdateError } = await adminClient
    .from("gre_mis_users")
    .update({
      role: targetRole,
      gre_user_id: greUserId,
      gre_login_name: greLoginName || null,
      gre_sync_status: "synced",
      gre_sync_message: syncMessage,
      gre_synced_at: syncedAt,
      gre_pending_role: null,
      gre_activation_mod_key: null,
      gre_activation_requested_at: null,
      updated_at: syncedAt,
    })
    .eq("id", requireString(user.id));
  if (userUpdateError) throw new Error(userUpdateError.message);

  if (["admin", "moderator", "curator"].includes(targetRole)) {
    await syncCanonicalCuratorRowForUser(
      user,
      targetRole === "curator"
        ? "GRE curator role synced successfully."
        : `GRE role synced as ${targetRole}; curator allocations remain active on MIS.`,
    );
  } else {
    const { error: curatorError } = await adminClient
      .from("gre_mis_curators")
      .update({
        is_active: false,
        gre_sync_status: "synced",
        gre_sync_message: targetRole === "user" || targetRole === "moderator"
          ? "Curator access removed from GRE and MIS."
          : `GRE curator role removed. Current GRE role is ${targetRole}.`,
        gre_synced_at: syncedAt,
      })
      .eq("user_id", user.id);
    if (curatorError) throw new Error(curatorError.message);
  }

  if (targetRole === "admin") {
    const { error: adminError } = await adminClient.from("gre_mis_admins").upsert({
      email: requireString(user.email).toLowerCase(),
      display_name: user.full_name,
    });
    if (adminError) throw new Error(adminError.message);
  } else {
    const { error: adminError } = await adminClient
      .from("gre_mis_admins")
      .delete()
      .eq("email", requireString(user.email).toLowerCase());
    if (adminError) throw new Error(adminError.message);
  }
}

async function syncRoleArtifactsForUser(user: Record<string, unknown>, nextRole: string, syncMessage: string) {
  const syncedAt = new Date().toISOString();
  const email = requireString(user.email).toLowerCase();
  if (["admin", "moderator", "curator"].includes(nextRole)) {
    await syncCanonicalCuratorRowForUser(user, syncMessage);
  } else {
    const { error: curatorError } = await adminClient
      .from("gre_mis_curators")
      .update({
        is_active: false,
        gre_sync_status: "synced",
        gre_sync_message: syncMessage,
        gre_synced_at: syncedAt,
      })
      .or(`user_id.eq.${requireString(user.id)},email.eq.${email}`);
    if (curatorError) throw new Error(curatorError.message);
  }

  if (nextRole === "admin") {
    const { error: adminError } = await adminClient.from("gre_mis_admins").upsert({
      email,
      display_name: user.full_name,
    });
    if (adminError) throw new Error(adminError.message);
  } else {
    const { error: adminError } = await adminClient
      .from("gre_mis_admins")
      .delete()
      .eq("email", email);
    if (adminError) throw new Error(adminError.message);
  }
}

async function updateUserRole(userId: string, targetRoleInput: string) {
  const targetRole = requireString(targetRoleInput).toLowerCase();
  if (!["user", "curator", "moderator", "admin"].includes(targetRole)) throw new Error("Invalid role selected.");

  const { data: user, error } = await adminClient
    .from("gre_mis_users")
    .select("id, username, first_name, full_name, email, phone, role, gre_user_id, gre_login_name, gre_sync_status, gre_pending_role, gre_activation_mod_key")
    .eq("id", userId)
    .single();
  if (error || !user) throw new Error(error?.message || "User not found.");

  if (user.role === targetRole) {
    return { ok: true, status: "unchanged", role: targetRole, message: `${user.full_name || user.username} is already ${targetRole}.` };
  }

  if (user.role === "admin" && targetRole !== "admin") {
    const { count, error: countError } = await adminClient
      .from("gre_mis_users")
      .select("id", { count: "exact", head: true })
      .eq("role", "admin")
      .eq("is_active", true)
      .neq("id", userId);
    if (countError) throw new Error(countError.message);
    if (!count) throw new Error("At least one admin must remain active in MIS.");
  }

  if (targetRole === "user" && user.role === "user") {
    return { ok: true, status: "unchanged", role: targetRole, message: `${user.full_name || user.username} is already user.` };
  }

  const syncedAt = new Date().toISOString();
  const hasGreMapping = parseNumber(user.gre_user_id, 0) > 0;
  const { data: updatedUser, error: updateError } = await adminClient
    .from("gre_mis_users")
    .update({
      role: targetRole,
      gre_pending_role: null,
      gre_activation_mod_key: null,
      gre_activation_requested_at: null,
      gre_sync_status: hasGreMapping ? "mapped_role_separate" : "local_only",
      gre_sync_message: hasGreMapping
        ? `MIS role updated to ${targetRole}. GRE Website role was not changed.`
        : `MIS role updated to ${targetRole}. No mapped GRE Website user was changed.`,
      updated_at: syncedAt,
    })
    .eq("id", userId)
    .select("id, username, first_name, full_name, email, phone, role, gre_user_id, gre_login_name")
    .single();
  if (updateError || !updatedUser) throw new Error(updateError?.message || "MIS user role could not be updated.");

  await syncRoleArtifactsForUser(
    updatedUser as Record<string, unknown>,
    targetRole,
    `MIS role updated to ${targetRole}; GRE Website role intentionally left unchanged.`,
  );

  return {
    ok: true,
    status: parseNumber(updatedUser.gre_user_id, 0) > 0 ? "mapped_role_separate" : "local_only",
    role: targetRole,
    greUserId: parseNumber(updatedUser.gre_user_id, 0) || null,
    greLoginName: requireString(updatedUser.gre_login_name),
    message: `${updatedUser.full_name || updatedUser.username} is now ${targetRole} on GRE MIS. GRE Website role was not changed.`,
  };
}

async function completeUserRoleActivation(userId: string, otpInput: string) {
  const otp = requireString(otpInput);
  if (!otp) throw new Error("OTP is required.");

  const { data: user, error } = await adminClient
    .from("gre_mis_users")
    .select("id, username, first_name, full_name, email, phone, role, gre_user_id, gre_login_name, gre_pending_role, gre_activation_mod_key")
    .eq("id", userId)
    .single();
  if (error || !user) throw new Error(error?.message || "User not found.");

  const pendingRole = requireString(user.gre_pending_role).toLowerCase();
  if (!["curator", "admin"].includes(pendingRole)) {
    throw new Error("No pending GRE activation is currently stored for this user.");
  }

  const greUserId = parseNumber(user.gre_user_id, 0);
  const modKey = requireString(user.gre_activation_mod_key);
  if (!greUserId || !modKey) {
    throw new Error("GRE activation details are incomplete. Please retry the role update.");
  }

  await activateGreUserWithOtp(greUserId, otp, modKey);
  await fetchGreTenantUsers(true);
  const resolution = await resolveExistingGreUser(user);
  const resolvedGreUserId = resolution.greUserId || greUserId;
  const resolvedGreLogin = resolution.greLoginName || requireString(user.gre_login_name) || normalizePhoneLogin(user.phone);

  const syncedAt = new Date().toISOString();
  const { data: updatedUser, error: updateError } = await adminClient
    .from("gre_mis_users")
    .update({
      role: pendingRole,
      gre_user_id: resolvedGreUserId,
      gre_login_name: resolvedGreLogin || null,
      gre_sync_status: "mapped_role_separate",
      gre_sync_message: `GRE account activated. MIS role updated to ${pendingRole}; GRE Website role was not changed.`,
      gre_synced_at: syncedAt,
      gre_pending_role: null,
      gre_activation_mod_key: null,
      gre_activation_requested_at: null,
      updated_at: syncedAt,
    })
    .eq("id", requireString(user.id))
    .select("id, username, first_name, full_name, email, phone, role, gre_user_id, gre_login_name")
    .single();
  if (updateError || !updatedUser) throw new Error(updateError?.message || "Activated MIS user could not be updated.");

  await syncRoleArtifactsForUser(
    updatedUser as Record<string, unknown>,
    pendingRole,
    `GRE account activated. MIS role updated to ${pendingRole}; GRE Website role intentionally left unchanged.`,
  );

  return {
    ok: true,
    status: "mapped_role_separate",
    role: pendingRole,
    greUserId: resolvedGreUserId,
    greLoginName: resolvedGreLogin,
    message: `${updatedUser.full_name || updatedUser.username} is now activated and ${pendingRole} on GRE MIS. GRE Website role was not changed.`,
  };
}

async function removeManagedUser(userId: string, removalMode = "org_only") {
  const { data: user, error } = await adminClient
    .from("gre_mis_users")
    .select("id, username, first_name, full_name, email, phone, role, is_active, gre_user_id, gre_login_name")
    .eq("id", userId)
    .single();
  if (error || !user) throw new Error(error?.message || "User not found.");

  if (requireString(user.role) === "admin") {
    const { count, error: countError } = await adminClient
      .from("gre_mis_users")
      .select("id", { count: "exact", head: true })
      .eq("role", "admin")
      .eq("is_active", true)
      .neq("id", userId);
    if (countError) throw new Error(countError.message);
    if (!count) throw new Error("At least one admin must remain active in MIS.");
  }

  const greResolution = await resolveExistingGreUser(user);
  if (removalMode === "full_account") {
    if (!greResolution.greUserId) {
      throw new Error("This user is not mapped to a GRE account yet, so complete GRE account removal cannot be attempted.");
    }
    await attemptDeactivateGreWorkforceUser(greResolution.greUserId);
    await removeGreTenantRoles(greResolution.greUserId);
  } else if (greResolution.greUserId) {
    await removeGreTenantRoles(greResolution.greUserId);
  }

  const { data: curatorRows, error: curatorFetchError } = await adminClient
    .from("gre_mis_curators")
    .select("id")
    .or(`user_id.eq.${userId},email.eq.${requireString(user.email).toLowerCase()}`);
  if (curatorFetchError) throw new Error(curatorFetchError.message);

  const curatorIds = (Array.isArray(curatorRows) ? curatorRows : []).map((row) => requireString(row.id)).filter(Boolean);
  if (curatorIds.length) {
    const { error: needError } = await adminClient
      .from("gre_mis_needs")
      .update({ curator_id: null, updated_at: new Date().toISOString() })
      .in("curator_id", curatorIds);
    if (needError) throw new Error(needError.message);
  }

  const { error: curatorDeleteError } = await adminClient
    .from("gre_mis_curators")
    .delete()
    .or(`user_id.eq.${userId},email.eq.${requireString(user.email).toLowerCase()}`);
  if (curatorDeleteError) throw new Error(curatorDeleteError.message);

  const { error: adminDeleteError } = await adminClient
    .from("gre_mis_admins")
    .delete()
    .eq("email", requireString(user.email).toLowerCase());
  if (adminDeleteError) throw new Error(adminDeleteError.message);

  const { error: userDeleteError } = await adminClient
    .from("gre_mis_users")
    .delete()
    .eq("id", userId);
  if (userDeleteError) throw new Error(userDeleteError.message);

  await fetchGreTenantUsers(true);

  return {
    ok: true,
    removalMode,
    removedGreRoles: Boolean(greResolution.greUserId),
    message:
      removalMode === "full_account"
        ? `${user.full_name || user.username} was removed from MIS, their GRE organisation roles were cleared, and a GRE complete account removal attempt was submitted.`
        : `${user.full_name || user.username} was removed from MIS and their GRE organisation roles were cleared.`,
  };
}

function attachmentDataUrl(value: unknown) {
  if (value && typeof value === "object" && !Array.isArray(value)) {
    return requireString((value as Record<string, unknown>).dataUrl);
  }
  return "";
}

function attachmentName(value: unknown) {
  if (value && typeof value === "object" && !Array.isArray(value)) {
    return requireString((value as Record<string, unknown>).name);
  }
  return "";
}

function attachmentMimeType(value: unknown) {
  if (value && typeof value === "object" && !Array.isArray(value)) {
    return requireString((value as Record<string, unknown>).type);
  }
  return "";
}

function sanitizeFileName(value: string) {
  const cleaned = value.replace(/[^a-zA-Z0-9._-]+/g, "-").replace(/-+/g, "-").replace(/^-|-$/g, "");
  return cleaned || `asset-${Date.now()}`;
}

function parseDataUrl(value: string) {
  const match = value.match(/^data:([^;,]+)?(?:;charset=[^;,]+)?;base64,(.+)$/);
  if (!match) return null;
  return {
    mimeType: requireString(match[1]) || "application/octet-stream",
    base64: match[2],
  };
}

async function uploadAttachmentToGithub(
  attachment: unknown,
  folder: string,
  preferredName: string,
) {
  const dataUrl = attachmentDataUrl(attachment);
  if (!dataUrl) return null;
  const parsed = parseDataUrl(dataUrl);
  if (!parsed) return dataUrl;
  if (!githubAssetToken) return dataUrl;

  const sourceName = attachmentName(attachment) || preferredName;
  const safeName = sanitizeFileName(sourceName);
  const path = `${githubAssetRoot}/${folder}/${Date.now()}-${safeName}`;
  const response = await fetch(`https://api.github.com/repos/${githubAssetRepo}/contents/${encodeURIComponent(path).replace(/%2F/g, "/")}`, {
    method: "PUT",
    headers: {
      "Authorization": `Bearer ${githubAssetToken}`,
      "Accept": "application/vnd.github+json",
      "Content-Type": "application/json",
      "X-GitHub-Api-Version": "2022-11-28",
    },
    body: JSON.stringify({
      message: `Upload GRE MIS asset ${safeName}`,
      branch: githubAssetBranch,
      content: parsed.base64,
    }),
  });
  if (!response.ok) {
    const message = await response.text();
    throw new Error(`GitHub asset upload failed for ${sourceName}: ${message}`);
  }
  return `https://raw.githubusercontent.com/${githubAssetRepo}/${githubAssetBranch}/${path}`;
}

function buildLocalContactDetails(payload: Record<string, unknown>) {
  const explicit = requireString(payload.product_contact_details || payload.contact_details);
  if (explicit) return explicit;
  return [
    requireString(payload.submitter_name),
    requireString(payload.submitter_email),
    requireString(payload.submitter_phone),
  ].filter(Boolean).join(" | ");
}

async function resolveLocalTraderForSolution(payload: Record<string, unknown>, submissionId: string) {
  const requestedTraderId = requireString(payload.existing_trader_id);
  const organizationName = requireString(payload.organization_name);
  const submitterEmail = requireString(payload.submitter_email).toLowerCase();
  const submitterPhone = requireString(payload.submitter_phone);
  const submitterName = requireString(payload.submitter_name);
  const nowIso = new Date().toISOString();

  let trader: Record<string, unknown> | null = null;
  if (requestedTraderId) {
    const { data, error } = await adminClient
      .from("traders")
      .select("*")
      .eq("trader_id", requestedTraderId)
      .maybeSingle();
    if (error) throw new Error(error.message);
    trader = data;
  }

  if (trader) {
    const patch = {
      organisation_name: organizationName || requireString(trader.organisation_name || trader.trader_name),
      trader_name: requireString(trader.trader_name || organizationName),
      email: submitterEmail || requireString(trader.email),
      mobile: submitterPhone || requireString(trader.mobile),
      poc_name: submitterName || requireString(trader.poc_name),
      association_status: requireString(trader.association_status) || "Approved",
      raw_payload: {
        ...(trader.raw_payload && typeof trader.raw_payload === "object" ? trader.raw_payload as Record<string, unknown> : {}),
        mis_local_solution_contact_update: {
          submission_id: submissionId,
          organization_name: organizationName,
          submitter_name: submitterName,
          submitter_email: submitterEmail,
          submitter_phone: submitterPhone,
          updated_at: nowIso,
        },
      },
    };
    const { data: updated, error: updateError } = await adminClient
      .from("traders")
      .update(patch)
      .eq("trader_id", requireString(trader.trader_id))
      .select("*")
      .single();
    if (updateError) throw new Error(updateError.message);
    return updated as Record<string, unknown>;
  }

  const traderId = `MIS-TRADER-${crypto.randomUUID()}`;
  const row = {
    trader_id: traderId,
    trader_name: organizationName,
    organisation_name: organizationName,
    mobile: submitterPhone || null,
    email: submitterEmail || null,
    poc_name: submitterName || null,
    tenant_id: null,
    profile_id: null,
    description: null,
    short_description: null,
    tagline: null,
    website: null,
    created_at_source: nowIso,
    association_status: "MIS Local",
    raw_payload: {
      source: "gre_mis_local_solution_submission",
      submission_id: submissionId,
      organization_name: organizationName,
      submitter_name: submitterName,
      submitter_email: submitterEmail,
      submitter_phone: submitterPhone,
    },
  };
  const { data, error } = await adminClient.from("traders").insert(row).select("*").single();
  if (error) throw new Error(error.message);
  return data as Record<string, unknown>;
}

async function createLocalSolutionFromSubmission(
  submissionId: string,
  payload: Record<string, unknown>,
  actorEmail: string,
) {
  const nowIso = new Date().toISOString();
  const trader = await resolveLocalTraderForSolution(payload, submissionId);
  const traderId = requireString(trader.trader_id);
  const solutionId = `MIS-SOLUTION-${crypto.randomUUID()}`;
  const offeringId = `MIS-OFFERING-${crypto.randomUUID()}`;
  const offeringCategory = requireString(payload.offering_category) || "Service offerings";
  const offeringGroup = requireString(payload.offering_group) || offeringCategory.replace(/\s+offerings$/i, "").trim() || "Service";
  const offeringType = Array.isArray(payload.offering_type)
    ? String(payload.offering_type[0] || "")
    : requireString(payload.offering_type);
  const offeringName = requireString(payload.offering_name);
  const offeringDescription = requireString(payload.about_offering_text);
  const offeringSearchDescription = requireString(payload.translated_about_offering_text_en || offeringDescription);
  const solutionName = requireString(payload.solution_name || offeringName);
  const solutionDescription = requireString(payload.about_solution_text || offeringDescription || offeringName);
  const solutionSearchDescription = requireString(payload.translated_about_solution_text_en || solutionDescription);
  const tags = uniqueStrings(asStringArray(payload.tags));
  const languages = normalizeLanguageArray(payload.languages);
  const geographies = uniqueStrings(asStringArray(payload.geographies));
  const locationAvailability = uniqueStrings(asStringArray(payload.location_availability));
  const contactDetails = buildLocalContactDetails(payload);
  const audience = "Individuals, Groups, SHGs, Organisations";
  const duration = [requireString(payload.duration), requireString(payload.duration_unit)].filter(Boolean).join(" ");
  const serviceCost = [requireString(payload.service_cost), requireString(payload.service_cost_unit)].filter(Boolean).join(" ");
  const productCost = parseBoolean(payload.product_cost_quote_on_scope) && !requireString(payload.product_cost)
    ? "Can be quoted after finalising scope"
    : requireString(payload.product_cost);
  const serviceBrochureUrl = attachmentDataUrl(payload.service_brochure_attachment) || null;
  const productBrochureUrl = attachmentDataUrl(payload.product_brochure_attachment) || null;
  const knowledgeContentUrl = attachmentDataUrl(payload.knowledge_content_attachment) || requireString(payload.knowledge_content_url) || null;
  const solutionImageUrl = attachmentDataUrl(payload.offering_image_attachment) || null;

  const rawPayload = {
    source: "gre_mis_local_solution_submission",
    submission_id: submissionId,
    approved_by: actorEmail,
    approved_at: nowIso,
    payload,
    files: {
      service_brochure_name: attachmentName(payload.service_brochure_attachment),
      product_brochure_name: attachmentName(payload.product_brochure_attachment),
      knowledge_content_name: attachmentName(payload.knowledge_content_attachment),
      offering_image_name: attachmentName(payload.offering_image_attachment),
    },
  };

  const solutionHtml = normalizeRichText(solutionDescription);
  const offeringHtml = normalizeRichText(offeringDescription);
  const offeringRules = classifyOfferingByRules({
    offering_name: offeringName,
    offering_group: offeringGroup,
    offering_type: offeringType,
    offering_category: offeringCategory,
    tags,
    languages,
    geographies,
    about_offering_text: offeringSearchDescription,
    contact_details: contactDetails,
  }, {
    solution_name: solutionName,
    about_solution_text: solutionSearchDescription,
  });

  const solutionRow = {
    solution_id: solutionId,
    trader_id: traderId,
    solution_name: solutionName,
    solution_status: "Approved in MIS",
    publish_status: "MIS Published",
    created_at_source: nowIso,
    about_solution_html: solutionHtml,
    about_solution_text: stripHtml(solutionHtml),
    solution_image_url: solutionImageUrl || null,
    raw_payload: rawPayload,
  };

  const offeringRow = {
    offering_id: offeringId,
    solution_id: solutionId,
    trader_id: traderId,
    publish_status: "MIS Published",
    created_at_source: nowIso,
    offering_name: offeringName,
    offering_category: offeringCategory,
    offering_group: offeringGroup,
    offering_type: offeringType,
    domain_6m: offeringRules.sixMSignals.join(", ") || null,
    primary_valuechain_id: null,
    primary_valuechain: null,
    primary_application_id: null,
    primary_application: null,
    valuechains: [] as string[],
    applications: [] as string[],
    tags,
    languages,
    geographies,
    geographies_raw: geographies.join("; "),
    about_offering_html: offeringHtml,
    about_offering_text: stripHtml(offeringHtml),
    audience,
    trainer_name: requireString(payload.trainer_name) || null,
    trainer_email: requireString(payload.trainer_email).toLowerCase() || null,
    trainer_phone: requireString(payload.trainer_phone) || null,
    trainer_details_html: normalizeRichText(payload.trainer_details_text),
    trainer_details_text: stripHtml(normalizeRichText(payload.trainer_details_text)),
    duration: duration || null,
    prerequisites: requireString(payload.prerequisites) || null,
    service_cost: serviceCost || null,
    support_post_service: requireString(payload.support_post_service) || null,
    support_post_service_cost: requireString(payload.support_post_service_cost) || null,
    delivery_mode: requireString(payload.delivery_mode) || null,
    certification_offered: requireString(payload.certification_offered) || null,
    cost_remarks: requireString(payload.cost_remarks) || null,
    location_availability: locationAvailability.join(", ") || null,
    service_brochure_url: serviceBrochureUrl || null,
    grade_capacity: requireString(payload.grade_capacity) || null,
    product_cost: productCost || null,
    lead_time: requireString(payload.lead_time) || null,
    support_details: requireString(payload.support_details) || null,
    product_brochure_url: productBrochureUrl || null,
    knowledge_content_url: knowledgeContentUrl || null,
    contact_details: contactDetails || null,
    gre_link: null,
    search_document: buildSearchDocument([
      solutionName,
      offeringName,
      offeringCategory,
      offeringGroup,
      offeringType,
      tags,
      languages,
      geographies,
      offeringDescription,
      offeringSearchDescription,
      solutionDescription,
      solutionSearchDescription,
      requireString(trader.organisation_name || trader.trader_name),
      contactDetails,
    ]),
    last_import_id: null,
    raw_payload: rawPayload,
    source_row_signature: stableRowSignature(rawPayload),
  };

  const [solutionResult, offeringResult] = await Promise.all([
    adminClient.from("solutions").insert(solutionRow).select("solution_id").single(),
    adminClient.from("offerings").insert(offeringRow).select("offering_id").single(),
  ]);
  if (solutionResult.error) throw new Error(solutionResult.error.message);
  if (offeringResult.error) throw new Error(offeringResult.error.message);

  enrichOfferingIntelligence(offeringRow, solutionRow, trader, defaultAiProvider || "openrouter").catch((aiError) => {
    console.warn("Offering intelligence enrichment failed:", aiError instanceof Error ? aiError.message : String(aiError));
  });

  try {
    const [serviceUrl, productUrl, knowledgeUrl, imageUrl] = await Promise.all([
      uploadAttachmentToGithub(payload.service_brochure_attachment, "service-brochures", `${offeringName || "service-offering"}-${attachmentName(payload.service_brochure_attachment) || "brochure"}`),
      uploadAttachmentToGithub(payload.product_brochure_attachment, "product-brochures", `${offeringName || "product-offering"}-${attachmentName(payload.product_brochure_attachment) || "brochure"}`),
      uploadAttachmentToGithub(payload.knowledge_content_attachment, "knowledge-content", `${offeringName || "knowledge-offering"}-${attachmentName(payload.knowledge_content_attachment) || "content"}`),
      uploadAttachmentToGithub(payload.offering_image_attachment, "offering-images", `${offeringName || "offering"}-${attachmentName(payload.offering_image_attachment) || "image"}`),
    ]);
    const patches = [];
    if (serviceUrl) patches.push(adminClient.from("offerings").update({ service_brochure_url: serviceUrl }).eq("offering_id", offeringId));
    if (productUrl) patches.push(adminClient.from("offerings").update({ product_brochure_url: productUrl }).eq("offering_id", offeringId));
    if (knowledgeUrl) patches.push(adminClient.from("offerings").update({ knowledge_content_url: knowledgeUrl }).eq("offering_id", offeringId));
    if (imageUrl) patches.push(adminClient.from("solutions").update({ solution_image_url: imageUrl }).eq("solution_id", solutionId));
    await Promise.all(patches);
  } catch (uploadError) {
    console.warn("Attachment upload failed:", uploadError instanceof Error ? uploadError.message : String(uploadError));
  }

  return {
    traderId,
    solutionId,
    offeringId,
  };
}

async function suggestSolutionTags(payload: Record<string, unknown>) {
  payload = await normalizeSubmissionTranslations("solution", payload);
  const sourceLanguage = requireString(payload.source_language || payload.sourceLanguage).toLowerCase();
  const normalized = {
    offering_name: requireString(payload.offering_name),
    offering_category: requireString(payload.offering_category),
    offering_type: requireString(payload.offering_type),
    about_offering_text: requireString(payload.translated_about_offering_text_en || payload.about_offering_text),
    trainer_details_text: requireString(payload.trainer_details_text),
    organization_name: requireString(payload.organization_name),
    contact_details: requireString(payload.contact_details),
  };
  const rules = classifyOfferingByRules({
    offering_name: normalized.offering_name,
    offering_category: normalized.offering_category,
    offering_group: normalized.offering_category.replace(/\s+offerings$/i, ""),
    offering_type: normalized.offering_type,
    about_offering_text: normalized.about_offering_text,
    contact_details: normalized.contact_details,
  }, {
    solution_name: normalized.offering_name,
    about_solution_text: normalized.about_offering_text,
  });
  const normalizeSolutionTag = (tag: unknown) =>
    requireString(tag)
      .toLowerCase()
      .replace(/[_/]+/g, " ")
      .replace(/\blow[\s-]+cost\b/g, "low cost")
      .replace(/\bdecentralised\b/g, "decentralized")
      .replace(/\s+/g, " ")
      .trim();
  const collapseSolutionTags = (values: unknown[]) => {
    const normalizedTags = uniqueStrings(
      values
        .map((entry) => normalizeSolutionTag(entry))
        .filter((entry) => !isWeakSolutionTag(entry)),
    );
    const phraseTags = normalizedTags.filter((tag) => tag.includes(" "));
    const compactTags = normalizedTags.filter((tag) => {
      const words = tag.split(" ").filter(Boolean);
      if (words.length > 1) return true;
      const singular = words[0]?.replace(/s$/i, "") || "";
      return !phraseTags.some((phrase) => {
        if (phrase === tag) return false;
        const phraseWords = phrase.split(" ").filter(Boolean);
        return phraseWords.includes(tag) || (singular && phraseWords.includes(singular));
      });
    });
    return compactTags.slice(0, 12);
  };
  const weakSolutionTags = new Set([
    "service",
    "services",
    "solution",
    "solutions",
    "support",
    "offering",
    "offerings",
    "provider",
    "product",
    "knowledge",
    "training",
  ]);
  const isWeakSolutionTag = (tag: unknown) => {
    const normalizedTag = normalizeSolutionTag(tag);
    if (!normalizedTag || normalizedTag.length < 3) return true;
    const parts = normalizedTag.split(" ").filter(Boolean);
    if (!parts.length) return true;
    if (weakSolutionTags.has(normalizedTag)) return true;
    if (parts.every((part) => weakSolutionTags.has(part) || /^\d+$/.test(part))) return true;
    return false;
  };
  let aiFallbackReason = "";
  try {
    const ai = await callAiJsonWithOrder(["gemini", "openai"], `You are helping classify a rural economy solution offering for AskGRE search discovery.

Return valid JSON only in this shape:
{
  "tags": ["", ""]
}

Rules:
- return 8 to 12 tags
- prefer phrase-level discovery tags, not raw token fragments
- prioritize use-case, value addition, beneficiary segment, deployment context, technical capability, commodity, and end-product language
- preserve meaningful multi-word phrases wherever possible
- prefer concrete outputs such as "mango processing", "fruit drying", "achar production", "juice processing", "food preservation"
- include sector/domain context when useful, such as "agricultural products", "rural livelihoods", "smallholder farmers"
- avoid generic filler like "service", "solution", "support", "offering", "provider", "product", "value", "addition", "processing" when they appear as weak standalone words
- avoid repeating single words from the description as separate tags when a better phrase exists
- each tag should be 1 to 4 words
- do not include numbering

Example:
Input offering name: Mango Value Addition
Input description: We offer services for Mango processing. Mainly wild mangoes. Drying and converting them into value added products like Achar, Amchur, Juices.
Good output:
{
  "tags": [
    "mango processing",
    "value addition",
    "wild mangoes",
    "fruit drying",
    "achar production",
    "amchur powder",
    "juice processing",
    "food preservation",
    "agricultural products",
    "rural livelihoods"
  ]
}

Organisation: ${normalized.organization_name}
Offering Category: ${normalized.offering_category}
Offering Type: ${normalized.offering_type}
Offering Name: ${normalized.offering_name}
Offering Description: ${normalized.about_offering_text}
Facilitator / Contact Notes: ${normalized.trainer_details_text || normalized.contact_details}`);
    const tags = collapseSolutionTags([
      ...asStringArray(ai.tags),
      ...buildSolutionTagDraft({
        offeringName: normalized.offering_name,
        offeringDescription: normalized.about_offering_text,
        organizationName: normalized.organization_name,
        rules,
      }),
    ]);
    if (tags.length) {
      const finalTags = isHindiSourceLanguage(sourceLanguage)
        ? await Promise.all(tags.map((tag) => translateTextWithLibreTranslate(tag, "en", "hi")))
        : tags;
      return {
        ok: true,
        tags: finalTags,
        message: "AI tags added. You can remove any tag before submitting.",
      };
    }
    aiFallbackReason = "AI returned no usable tags.";
  } catch (error) {
    aiFallbackReason = error instanceof Error ? error.message : String(error);
  }

  const tags = collapseSolutionTags(buildSolutionTagDraft({
    offeringName: normalized.offering_name,
    offeringDescription: [normalized.offering_type, normalized.about_offering_text].filter(Boolean).join(" | "),
    organizationName: normalized.organization_name,
    rules,
  }));
  const finalTags = isHindiSourceLanguage(sourceLanguage)
    ? await Promise.all(tags.map((tag) => translateTextWithLibreTranslate(tag, "en", "hi")))
    : tags;
  return {
    ok: true,
    tags: finalTags,
    message: `AI fallback used: ${aiFallbackReason || "No usable AI response."} A rule-based tag draft was added instead.`,
  };
}

async function suggestNeedTags(payload: Record<string, unknown>) {
  payload = await normalizeSubmissionTranslations("need", payload);
  const sourceLanguage = requireString(payload.source_language || payload.sourceLanguage).toLowerCase();
  const normalized = {
    organization_name: requireString(payload.organization_name),
    offering_category: requireString(payload.offering_category),
    offering_type: requireString(payload.offering_type),
    thematic_area: requireString(payload.thematic_area),
    problem_statement: requireString(payload.translated_problem_statement_en || payload.problem_statement),
    deployment_locations: asStringArray(payload.deployment_locations),
  };
  const rules = classifyNeedByRules({
    organization_name: normalized.organization_name,
    curated_need: [normalized.thematic_area].filter(Boolean),
    curation_notes: "",
    problem_statement: [
      normalized.offering_category,
      normalized.offering_type,
      normalized.thematic_area,
      normalized.problem_statement,
      normalized.deployment_locations.join(" "),
    ].filter(Boolean).join(" | "),
  });

  let aiFallbackReason = "";
  try {
    const ai = await callAiJson("gemini", `You are helping classify a rural economy need for solution matching.

Return valid JSON only in this shape:
{
  "tags": ["", ""]
}

Rules:
- give 8 to 12 tags
- prefer exact phrases from the problem statement when they express solution intent
- prioritize:
  1. core problem domain
  2. deployment context
  3. desired solution attributes
  4. beneficiary or operating context
- preserve strong multi-word phrases such as "street lighting", "low cost", "last mile delivery", "village level", "small habitations", "remote settlements"
- avoid generic filler, grammar fragments, or intro-statistics like "over", "demands", "raised", "service", "offerings", "have been"
- do not include broad labels like "solution" or "support" unless part of a meaningful phrase
- keep each tag to 1 to 4 words
- return plain tags only, not sentences

Organisation: ${normalized.organization_name}
Offering Category: ${normalized.offering_category}
Offering Type: ${normalized.offering_type}
Broad Need Group: ${normalized.thematic_area}
Place of Deployment: ${normalized.deployment_locations.join("; ")}
Problem Statement: ${normalized.problem_statement}`);
    const aiTags = asStringArray(ai.tags)
      .map((entry) => normalizeNeedTag(entry))
      .filter((entry) => !isWeakNeedTag(entry));
    const tags = uniqueStrings([
      ...aiTags,
      ...extractNeedPriorityPhrases(normalized.problem_statement).filter((entry) => !aiTags.includes(entry)),
    ]).slice(0, 12);
    if (tags.length) {
      const finalTags = isHindiSourceLanguage(sourceLanguage)
        ? await Promise.all(tags.map((tag) => translateTextWithLibreTranslate(tag, "en", "hi")))
        : tags;
      return {
        ok: true,
        tags: finalTags,
        message: "AI keywords added. You can remove any keyword before submitting.",
      };
    }
    aiFallbackReason = "AI returned no usable keywords.";
  } catch (error) {
    aiFallbackReason = error instanceof Error ? error.message : String(error);
  }

  const tags = buildNeedTagDraft({
    thematicArea: normalized.thematic_area,
    problemStatement: normalized.problem_statement,
    rules,
  });
  const finalTags = isHindiSourceLanguage(sourceLanguage)
    ? await Promise.all(tags.map((tag) => translateTextWithLibreTranslate(tag, "en", "hi")))
    : tags;
  return {
    ok: true,
    tags: finalTags,
    message: `AI fallback used: ${aiFallbackReason || "No usable AI response."} A rule-based keyword draft was added instead.`,
  };
}

async function submitFormSubmission(
  submissionType: string,
  payload: Record<string, unknown>,
  sourceMode = "shared_link",
  userCtx?: { user?: Record<string, unknown> | null } | null,
) {
  const normalizedType = requireString(submissionType).toLowerCase();
  if (!["need", "solution"].includes(normalizedType)) throw new Error("Unsupported submission type.");
  payload = await normalizeSubmissionTranslations(normalizedType, payload);
  const organizationName = requireString(payload.organization_name || payload.organizationName);
  const existingTraderId = requireString(payload.existing_trader_id || payload.existingTraderId);
  const existingTraderName = requireString(payload.existing_trader_name || payload.existingTraderName);
  const submitterName = requireString(payload.submitter_name || payload.submitterName || userCtx?.user?.full_name || userCtx?.user?.first_name);
  const submitterEmail = requireString(payload.submitter_email || payload.submitterEmail || userCtx?.user?.email).toLowerCase();
  const submitterPhone = requireString(payload.submitter_phone || payload.submitterPhone || userCtx?.user?.phone);
  const shareContext = requireString(payload.share_context || payload.shareContext);
  const demandBroadcastNeeded = parseBoolean(payload.demand_broadcast_needed) ?? false;

  if (!organizationName) throw new Error("Organization name is required.");
  let trader: Record<string, unknown> | null = null;
  if (normalizedType !== "solution") {
    if (existingTraderId) {
      const { data, error: traderError } = await adminClient
        .from("traders")
        .select("trader_id, organisation_name, trader_name")
        .eq("trader_id", existingTraderId)
        .maybeSingle();
      if (traderError) throw new Error(traderError.message);
      if (!data) throw new Error("Selected GRE supplier organization could not be found.");
      trader = data;
    }
  } else if (existingTraderId) {
    const { data, error: traderError } = await adminClient
      .from("traders")
      .select("trader_id, organisation_name, trader_name")
      .eq("trader_id", existingTraderId)
      .maybeSingle();
    if (traderError) throw new Error(traderError.message);
    trader = data;
  }

  const organisationId = await ensureGreMisOrganisation(
    trader ? requireString(trader.organisation_name || trader.trader_name) : organizationName,
    trader ? requireString(trader.trader_id) : existingTraderId,
    normalizedType === "solution" ? "solution_submission" : "need_submission",
  );
  if (sourceMode === "signed_in" && organisationId && submitterEmail) {
    await upsertOrganisationMembership({
      organisationId,
      userId: userCtx?.user?.id,
      userEmail: submitterEmail,
      role: "org_viewer",
      status: "pending",
      notes: "Membership request created from signed-in public submission.",
    });
  }

  const submissionRow = {
    submission_type: normalizedType,
    source_mode: sourceMode === "signed_in" ? "signed_in" : "shared_link",
    submitter_name: submitterName || null,
    submitter_email: submitterEmail || null,
    submitter_phone: submitterPhone || null,
    submitter_user_id: requireString(userCtx?.user?.id) || null,
    organization_name: organizationName,
    organisation_id: organisationId || null,
    existing_trader_id: trader ? requireString(trader.trader_id) : existingTraderId || null,
    existing_trader_name: trader ? requireString(trader.organisation_name || trader.trader_name) : existingTraderName || null,
    org_exists_on_gre: Boolean(trader),
    payload,
    share_context: shareContext || null,
    approval_status: "pending_admin",
    gre_sync_status: "pending_admin_review",
    gre_sync_message: "Submission is waiting for admin review.",
  };

  const { data, error } = await adminClient
    .from("gre_mis_form_submissions")
    .insert(submissionRow)
    .select("id")
    .single();
  if (error) throw new Error(error.message);

  let message = normalizedType === "solution"
    ? "Solution Submitted for Approval"
    : "Need Help Submitted for Approval";
  if (normalizedType === "solution") {
    sendSolutionSubmissionConfirmationEmail(payload).catch((mailError) => {
      const reason = requireString((mailError as { message?: string } | null)?.message) || "Unknown mail error.";
      console.warn(`Confirmation email could not be sent: ${reason}`);
    });
  } else if (normalizedType === "need") {
    sendNeedSubmissionConfirmationEmail({
      ...payload,
      demand_broadcast_needed: demandBroadcastNeeded,
    }).catch((mailError) => {
      const reason = requireString((mailError as { message?: string } | null)?.message) || "Unknown mail error.";
      console.warn(`Confirmation email could not be sent: ${reason}`);
    });
  }

  return {
    ok: true,
    id: data.id,
    message,
  };
}

async function approveFormSubmission(submissionId: string, decision: string, reviewNotes: string, actorEmail: string) {
  const { data: submission, error } = await adminClient
    .from("gre_mis_form_submissions")
    .select("*")
    .eq("id", submissionId)
    .single();
  if (error || !submission) throw new Error(error?.message || "Form submission not found.");

  if (decision === "reject") {
    if (["solution", "need"].includes(requireString(submission.submission_type))) {
      const { error: deleteError } = await adminClient
        .from("gre_mis_form_submissions")
        .delete()
        .eq("id", submissionId);
      if (deleteError) throw new Error(deleteError.message);
      return { ok: true, deleted: true };
    }
    const { error: rejectError } = await adminClient
      .from("gre_mis_form_submissions")
      .update({
        approval_status: "rejected",
        admin_review_notes: reviewNotes || "Rejected by admin.",
        reviewed_by_email: actorEmail,
        reviewed_at: new Date().toISOString(),
        gre_sync_status: "rejected",
        gre_sync_message: reviewNotes || "Rejected by admin.",
      })
      .eq("id", submissionId);
    if (rejectError) throw new Error(rejectError.message);
    return { ok: true };
  }

  const payload = (submission.payload && typeof submission.payload === "object") ? submission.payload as Record<string, unknown> : {};

  if (submission.submission_type === "need") {
    const localParentNeedId = requireString(payload.local_parent_need_id);
    if (localParentNeedId) {
      await updateLocalNeed(localParentNeedId, payload);
      const { data: refreshedNeed } = await adminClient
        .from("gre_mis_needs")
        .select("*")
        .eq("id", localParentNeedId)
        .maybeSingle();
      const { error: approveNeedEditError } = await adminClient
        .from("gre_mis_form_submissions")
        .update({
          approval_status: "approved",
          admin_review_notes: reviewNotes || "Approved by admin.",
          reviewed_by_email: actorEmail,
          reviewed_at: new Date().toISOString(),
          target_need_id: localParentNeedId,
          synced_to_gre: false,
          gre_sync_status: "synced_local_only",
          gre_sync_message: `Approved edit was applied to local help request ${localParentNeedId}. GRE website write-back is pending final validation.`,
        })
        .eq("id", submissionId);
      if (approveNeedEditError) throw new Error(approveNeedEditError.message);
      sendHelpRequestUpdateApprovedEmail(refreshedNeed || { ...payload, id: localParentNeedId }, actorEmail).catch((mailError) => {
        console.warn("Help request update email could not be sent:", mailError instanceof Error ? mailError.message : String(mailError));
      });
      return {
        ok: true,
        targetNeedId: localParentNeedId,
        message: `Help request edit was applied locally as ${localParentNeedId}. GRE website write-back is pending final validation.`,
      };
    }
    const nextNeedId = `FORM-${Date.now()}`;
    const deploymentLocations = uniqueStrings(asStringArray(payload.deployment_locations));
    const submittedKeywords = uniqueStrings(asStringArray(payload.keywords));
    const curatedNeed = uniqueStrings([requireString(payload.thematic_area)].filter(Boolean));
    const submittedOfferingCategory = requireString(payload.offering_category);
    const submittedOfferingType = requireString(payload.offering_type);
    const normalizedNeedKind = submittedOfferingCategory.replace(/\s+offerings$/i, "").toLowerCase();
    const normalizedServiceKind = submittedOfferingCategory === "Service offerings" ? submittedOfferingType || null : null;
    const validationReady = Boolean(curatedNeed.length || submittedKeywords.length);
    const baseRow = {
      id: nextNeedId,
      organization_name: requireString(payload.organization_name || submission.organization_name),
      contact_person: requireString(payload.contact_person),
      seeker_email: requireString(payload.seeker_email).toLowerCase(),
      seeker_phone: requireString(payload.seeker_phone),
      organisation_id: requireString(submission.organisation_id) || null,
      state: requireString(payload.state),
      district: requireString(payload.district),
      problem_statement: requireString(payload.problem_statement),
      status: "New",
      internal_status: "Need solution providers",
      demand_broadcast_needed: parseBoolean(payload.demand_broadcast_needed) ?? false,
      curated_need: curatedNeed,
      approval_status: "approved",
      source_kind: "shared_form_submission",
      next_action: "Allocate curator and continue curation",
      requested_on: new Date().toISOString(),
      last_status_change_at: new Date().toISOString(),
      ai_thematic_area: requireString(payload.thematic_area) || null,
      ai_need_kind: normalizedNeedKind || null,
      ai_service_kind: normalizedServiceKind,
      ai_keywords: submittedKeywords,
      ai_engine: "local_form",
      ai_enriched_at: new Date().toISOString(),
      ai_enrichment_status: validationReady ? "ready" : "ready_flagged",
      ai_validation_status: validationReady ? "ready" : "flagged",
      ai_validation_flags: validationReady ? [] : ["needs_review"],
      ai_confidence: validationReady ? 82 : 46,
    };
    const extendedRow = {
      ...baseRow,
      deployment_locations: deploymentLocations,
      submitted_keywords: submittedKeywords,
      submitted_thematic_area: requireString(payload.thematic_area) || null,
      submitted_offering_category: submittedOfferingCategory || null,
      submitted_offering_type: submittedOfferingType || null,
    };
    const { error: insertError } = await adminClient.from("gre_mis_needs").insert(extendedRow);
    if (insertError) {
      if (!isGreNeedsExtendedColumnError(insertError)) throw new Error(insertError.message);
      const { error: legacyInsertError } = await adminClient.from("gre_mis_needs").insert(baseRow);
      if (legacyInsertError) throw new Error(legacyInsertError.message);
    }

    const { error: approveError } = await adminClient
      .from("gre_mis_form_submissions")
      .update({
        approval_status: "approved",
        admin_review_notes: reviewNotes || "Approved by admin.",
        reviewed_by_email: actorEmail,
        reviewed_at: new Date().toISOString(),
        target_need_id: nextNeedId,
        synced_to_gre: false,
        gre_sync_status: "synced_local_only",
        gre_sync_message: `Need was saved to local Supabase successfully as ${nextNeedId}. This record will remain MIS-local and continue through curation inside MIS.`,
      })
      .eq("id", submissionId);
    if (approveError) throw new Error(approveError.message);
    await approveSubmitterMembershipForSubmission(submission, payload);
    generateSuggestedQuestionsForNeed(nextNeedId, actorEmail).catch((questionError) => {
      console.warn("Suggested questions could not be prepared automatically:", questionError instanceof Error ? questionError.message : String(questionError));
    });
    return {
      ok: true,
      targetNeedId: nextNeedId,
      message: `Need was saved to local Supabase successfully as ${nextNeedId}. Suggested questions to seeker are being prepared automatically.`,
    };
  }

  try {
    const localParentOfferingId = requireString(payload.local_parent_offering_id);
    if (localParentOfferingId) {
      const localUpdate = await updateLocalSolution(localParentOfferingId, payload, actorEmail);
      const greSyncStatus = localUpdate.greUpdatePending ? "gre_update_pending" : "synced_local_only";
      const greSyncMessage = localUpdate.greUpdatePending
        ? `Approved edit was applied to local offering ${localParentOfferingId}. The previous GRE version must be deleted before this edited version is resynced.`
        : `Approved edit was applied to local offering ${localParentOfferingId}.`;
      const { error: approveLocalEditError } = await adminClient
        .from("gre_mis_form_submissions")
        .update({
          approval_status: "approved",
          admin_review_notes: reviewNotes || "Approved by admin.",
          reviewed_by_email: actorEmail,
          reviewed_at: new Date().toISOString(),
          target_solution_id: requireString(payload.local_parent_solution_id) || null,
          synced_to_gre: false,
          gre_sync_status: greSyncStatus,
          gre_sync_message: greSyncMessage,
        })
        .eq("id", submissionId);
      if (approveLocalEditError) throw new Error(approveLocalEditError.message);
      return {
        ok: true,
        greSyncStatus,
        message: greSyncMessage,
        offeringId: localParentOfferingId,
      };
    }
    const localWrite = await createLocalSolutionFromSubmission(submissionId, payload, actorEmail);
    const greSyncStatus = "synced_local_only";
    const greSyncMessage = `Solution and offering were saved to local Supabase successfully. Local Solution ID ${localWrite.solutionId}, Local Offering ID ${localWrite.offeringId}. These records will be discoverable in AskGRE with View Details only.`;

    const nextPayload = {
      ...payload,
      local_trader_id: localWrite.traderId,
      local_solution_id: localWrite.solutionId,
      local_offering_id: localWrite.offeringId,
    };
    const { error: approveError } = await adminClient
      .from("gre_mis_form_submissions")
      .update({
        approval_status: "approved",
        admin_review_notes: reviewNotes || "Approved by admin.",
        reviewed_by_email: actorEmail,
        reviewed_at: new Date().toISOString(),
        payload: nextPayload,
        target_solution_id: String(localWrite.solutionId),
        existing_trader_id: localWrite.traderId,
        synced_to_gre: false,
        gre_sync_status: greSyncStatus,
        gre_sync_message: greSyncMessage,
      })
      .eq("id", submissionId);
    if (approveError) throw new Error(approveError.message);
    await approveSubmitterMembershipForSubmission(submission, nextPayload);
    invalidateAskGreSearchCache().catch(() => undefined);
    return {
      ok: true,
      greSyncStatus,
      message: greSyncMessage,
      solutionId: localWrite.solutionId,
      offeringId: localWrite.offeringId,
    };
  } catch (syncError) {
    const errorMessage = syncError instanceof Error ? syncError.message : String(syncError);
    const { error: patchError } = await adminClient
      .from("gre_mis_form_submissions")
      .update({
        approval_status: "pending_admin",
        admin_review_notes: reviewNotes || submission.admin_review_notes || null,
        gre_sync_status: "failed",
        gre_sync_message: errorMessage,
      })
      .eq("id", submissionId);
    if (patchError) throw new Error(`${errorMessage} (Also failed to store MIS sync failure: ${patchError.message})`);
    throw new Error(errorMessage);
  }
}

async function updateLocalNeed(needId: string, payload: Record<string, unknown>) {
  const { data: existing, error } = await adminClient
    .from("gre_mis_needs")
    .select("*")
    .eq("id", needId)
    .eq("source_kind", "shared_form_submission")
    .maybeSingle();
  if (error) throw new Error(error.message);
  if (!existing) throw new Error("Local need not found.");

  const submittedOfferingCategory = requireString(payload.submitted_offering_category || payload.offering_category || existing.submitted_offering_category);
  const submittedOfferingType = requireString(payload.submitted_offering_type || payload.offering_type || existing.submitted_offering_type);
  const submittedThematicArea = requireString(payload.submitted_thematic_area || payload.thematic_area || existing.submitted_thematic_area);
  const submittedKeywords = uniqueStrings(asStringArray(payload.submitted_keywords || payload.keywords || existing.submitted_keywords));
  const deploymentLocations = uniqueStrings(asStringArray(payload.deployment_locations || existing.deployment_locations));
  const stateFromDeployment = deploymentLocations.length
    ? deploymentLocations
      .map((entry) => entry.split(",").map((item) => requireString(item)).filter(Boolean))
      .map((parts) => parts.length >= 2 ? parts[parts.length - 2] : "")
      .find(Boolean)
    : "";
  const districtFromDeployment = deploymentLocations.length
    ? deploymentLocations
      .map((entry) => entry.split(",").map((item) => requireString(item)).filter(Boolean))
      .map((parts) => parts.length >= 3 ? parts[parts.length - 3] : parts[0] || "")
      .find(Boolean)
    : "";

  const basePatch = {
    organization_name: requireString(payload.organization_name || existing.organization_name),
    contact_person: requireString(payload.contact_person || existing.contact_person),
    seeker_email: requireString(payload.seeker_email || existing.seeker_email).toLowerCase(),
    seeker_phone: requireString(payload.seeker_phone || existing.seeker_phone),
    problem_statement: requireString(payload.problem_statement || existing.problem_statement),
    curated_need: uniqueStrings([submittedThematicArea].filter(Boolean)),
    state: stateFromDeployment || requireString(existing.state),
    district: districtFromDeployment || requireString(existing.district),
    updated_at: new Date().toISOString(),
  };
  const validationReady = Boolean(submittedThematicArea || submittedKeywords.length);

  const patch = {
    ...basePatch,
    deployment_locations: deploymentLocations,
    submitted_keywords: submittedKeywords,
    submitted_thematic_area: submittedThematicArea || null,
    submitted_offering_category: submittedOfferingCategory || null,
    submitted_offering_type: submittedOfferingType || null,
    ai_thematic_area: submittedThematicArea || null,
    ai_need_kind: submittedOfferingCategory.replace(/\s+offerings$/i, "").toLowerCase() || null,
    ai_service_kind: submittedOfferingCategory === "Service offerings" ? submittedOfferingType || null : null,
    ai_keywords: submittedKeywords,
    ai_engine: "local_form",
    ai_enriched_at: new Date().toISOString(),
    ai_enrichment_status: validationReady ? "ready" : "ready_flagged",
    ai_validation_status: validationReady ? "ready" : "flagged",
    ai_validation_flags: validationReady ? [] : ["needs_review"],
    ai_confidence: validationReady ? 82 : 46,
  };

  const { error: updateError } = await adminClient
    .from("gre_mis_needs")
    .update(patch)
    .eq("id", needId);
  if (updateError) {
    if (!isGreNeedsExtendedColumnError(updateError)) throw new Error(updateError.message);
    const legacyPatch = {
      ...basePatch,
      ai_thematic_area: submittedThematicArea || null,
      ai_need_kind: submittedOfferingCategory.replace(/\s+offerings$/i, "").toLowerCase() || null,
      ai_service_kind: submittedOfferingCategory === "Service offerings" ? submittedOfferingType || null : null,
      ai_keywords: submittedKeywords,
      ai_engine: "local_form",
      ai_enriched_at: new Date().toISOString(),
      ai_enrichment_status: validationReady ? "ready" : "ready_flagged",
      ai_validation_status: validationReady ? "ready" : "flagged",
      ai_validation_flags: validationReady ? [] : ["needs_review"],
      ai_confidence: validationReady ? 82 : 46,
    };
    const { error: legacyUpdateError } = await adminClient
      .from("gre_mis_needs")
      .update(legacyPatch)
      .eq("id", needId);
    if (legacyUpdateError) throw new Error(legacyUpdateError.message);
  }

  const { error: submissionUpdateError } = await adminClient
    .from("gre_mis_form_submissions")
    .update({
      payload: {
        ...(existing.raw_payload && typeof existing.raw_payload === "object" ? existing.raw_payload as Record<string, unknown> : {}),
        organization_name: patch.organization_name,
        contact_person: patch.contact_person,
        seeker_email: patch.seeker_email,
        seeker_phone: patch.seeker_phone,
        problem_statement: patch.problem_statement,
        deployment_locations: deploymentLocations,
        keywords: submittedKeywords,
        thematic_area: submittedThematicArea,
        offering_category: submittedOfferingCategory,
        offering_type: submittedOfferingType,
      },
      organization_name: patch.organization_name,
      existing_trader_name: patch.organization_name,
    })
    .eq("target_need_id", needId)
    .eq("submission_type", "need");
  if (submissionUpdateError) throw new Error(submissionUpdateError.message);

  try {
    await enrichNeedIntelligence({ ...existing, ...patch }, defaultAiProvider || "openrouter");
  } catch {}

  return { ok: true, message: "Local need updated successfully." };
}

async function deleteLocalNeed(needId: string) {
  const { data: need, error } = await adminClient
    .from("gre_mis_needs")
    .select("id, source_kind")
    .eq("id", needId)
    .eq("source_kind", "shared_form_submission")
    .maybeSingle();
  if (error) throw new Error(error.message);
  if (!need) throw new Error("Local need not found.");

  const { error: deleteNeedError } = await adminClient
    .from("gre_mis_needs")
    .delete()
    .eq("id", needId);
  if (deleteNeedError) throw new Error(deleteNeedError.message);

  await adminClient
    .from("gre_mis_form_submissions")
    .update({
      gre_sync_status: "deleted_local",
      gre_sync_message: "Local need deleted from MIS by admin.",
    })
    .eq("target_need_id", needId)
    .eq("submission_type", "need");

  return { ok: true, message: "Local need deleted successfully." };
}

async function updateFormSubmission(submissionId: string, update: Record<string, unknown>, actorEmail: string) {
  const { data: submission, error } = await adminClient
    .from("gre_mis_form_submissions")
    .select("*")
    .eq("id", submissionId)
    .single();
  if (error || !submission) throw new Error(error?.message || "Form submission not found.");
  if (requireString(submission.approval_status) !== "pending_admin") {
    throw new Error("Only pending submissions can be edited from the admin review queue.");
  }

  const payload = (update.payload && typeof update.payload === "object") ? update.payload as Record<string, unknown> : null;
  if (!payload) throw new Error("A valid submission payload is required.");

  const existingTraderId = requireString(update.existingTraderId || payload.existing_trader_id || submission.existing_trader_id);
  const isSolution = requireString(submission.submission_type) === "solution";
  let trader: Record<string, unknown> | null = null;
  if (existingTraderId) {
    const { data, error: traderError } = await adminClient
      .from("traders")
      .select("trader_id, trader_name, organisation_name")
      .eq("trader_id", existingTraderId)
      .maybeSingle();
    if (traderError) throw new Error(traderError.message);
    trader = data;
  }
  if (!trader && !isSolution) { /* GRE supplier selection is optional for needs */ }

  const organizationName =
    requireString(update.organizationName) ||
    requireString(payload.organization_name) ||
    requireString(trader?.organisation_name || trader?.trader_name);
  payload.organization_name = organizationName;
  payload.existing_trader_id = requireString(trader?.trader_id);
  payload.existing_trader_name = requireString(trader?.organisation_name || trader?.trader_name);

  const patch = {
    organization_name: organizationName,
    existing_trader_id: requireString(trader?.trader_id),
    existing_trader_name: requireString(trader?.organisation_name || trader?.trader_name),
    payload,
    admin_review_notes: requireString(update.adminReviewNotes) || submission.admin_review_notes || null,
  };

  const { error: updateError } = await adminClient
    .from("gre_mis_form_submissions")
    .update(patch)
    .eq("id", submissionId);
  if (updateError) throw new Error(updateError.message);

  return {
    ok: true,
    message: "Submission draft updated for admin review.",
  };
}

async function updateLocalSolution(offeringId: string, payload: Record<string, unknown>, actorEmail: string) {
  const normalizedOfferingId = requireString(offeringId);
  if (!normalizedOfferingId) throw new Error("Offering ID is required.");

  const { data: offering, error: offeringError } = await adminClient
    .from("offerings")
    .select("*, solution:solutions(*), trader:traders(*)")
    .eq("offering_id", normalizedOfferingId)
    .maybeSingle();
  if (offeringError) throw new Error(offeringError.message);
  if (!offering) throw new Error("Local solution offering not found.");
  if (requireString(offering.publish_status) !== "MIS Published") {
    throw new Error("Only locally managed MIS offerings can be edited here.");
  }

  const traderRow = Array.isArray(offering.trader) ? offering.trader[0] : offering.trader;
  const solutionRow = Array.isArray(offering.solution) ? offering.solution[0] : offering.solution;
  const offeringPayload = getStoredPayloadRecord(offering.raw_payload);
  const solutionPayload = getStoredPayloadRecord(solutionRow?.raw_payload);
  const originalPayload = Object.keys(offeringPayload).length ? offeringPayload : solutionPayload;
  const nowIso = new Date().toISOString();

  const organizationName = requireString(payload.organization_name || traderRow?.organisation_name || traderRow?.trader_name);
  const submitterName = requireString(payload.submitter_name || originalPayload.submitter_name || traderRow?.poc_name);
  const submitterEmail = requireString(payload.submitter_email || originalPayload.submitter_email || traderRow?.email).toLowerCase();
  const submitterPhone = requireString(payload.submitter_phone || originalPayload.submitter_phone || traderRow?.mobile);
  const offeringName = requireString(payload.offering_name || offering.offering_name);
  const offeringDescription = requireString(payload.about_offering_text || offering.about_offering_text);
  const offeringSearchDescription = requireString(payload.translated_about_offering_text_en || offeringDescription);
  const offeringCategory = requireString(payload.offering_category || offering.offering_category || "Service offerings");
  const offeringGroup = requireString(payload.offering_group || offering.offering_group || offeringCategory.replace(/\s+offerings$/i, "").trim() || "Service");
  const offeringType = requireString(payload.offering_type || offering.offering_type);
  const solutionName = requireString(payload.solution_name || offeringName || solutionRow?.solution_name);
  const solutionDescription = requireString(payload.about_solution_text || offeringDescription || solutionRow?.about_solution_text);
  const solutionSearchDescription = requireString(payload.translated_about_solution_text_en || solutionDescription);
  const tags = uniqueStrings(asStringArray(payload.tags || originalPayload.tags || offering.tags));
  if (!tags.length) throw new Error("At least one tag is required.");
  const languages = normalizeLanguageArray(payload.languages || originalPayload.languages || offering.languages);
  const geographies = uniqueStrings(asStringArray(payload.geographies || originalPayload.geographies || offering.geographies));
  const locationAvailability = uniqueStrings(asStringArray(payload.location_availability || originalPayload.location_availability)).join(", ") || requireString(offering.location_availability);
  const productCost = requireString(payload.product_cost || offering.product_cost);
  const hasPayloadServiceUnit = Object.prototype.hasOwnProperty.call(payload, "service_cost_unit");
  const serviceCostParts = splitServiceCostValue(
    payload.service_cost || originalPayload.service_cost || offering.service_cost,
    hasPayloadServiceUnit ? payload.service_cost_unit : originalPayload.service_cost_unit,
  );
  const serviceCost = [serviceCostParts.value, serviceCostParts.unit].filter(Boolean).join(" ");
  const contactDetails = buildLocalContactDetails({
    ...payload,
    submitter_name: submitterName,
    submitter_email: submitterEmail,
    submitter_phone: submitterPhone,
      contact_details: payload.contact_details || payload.product_contact_details || originalPayload.contact_details || offering.contact_details,
  });
  const offeringHtml = normalizeRichText(offeringDescription);
  const solutionHtml = normalizeRichText(solutionDescription);
  const nextServiceBrochureUrl =
    await uploadAttachmentToGithub(payload.service_brochure_attachment, "service-brochures", `${offeringName || "service-offering"}-${attachmentName(payload.service_brochure_attachment) || "brochure"}`) ||
    attachmentDataUrl(payload.service_brochure_attachment) ||
    requireString(payload.service_brochure_url || offering.service_brochure_url);
  const nextProductBrochureUrl =
    await uploadAttachmentToGithub(payload.product_brochure_attachment, "product-brochures", `${offeringName || "product-offering"}-${attachmentName(payload.product_brochure_attachment) || "brochure"}`) ||
    attachmentDataUrl(payload.product_brochure_attachment) ||
    requireString(payload.product_brochure_url || offering.product_brochure_url);
  const nextKnowledgeContentUrl =
    await uploadAttachmentToGithub(payload.knowledge_content_attachment, "knowledge-content", `${offeringName || "knowledge-offering"}-${attachmentName(payload.knowledge_content_attachment) || "content"}`) ||
    attachmentDataUrl(payload.knowledge_content_attachment) ||
    requireString(payload.knowledge_content_url || payload.knowledge_document_url || payload.knowledge_video_url || offering.knowledge_content_url);
  const nextSolutionImageUrl =
    await uploadAttachmentToGithub(payload.offering_image_attachment, "offering-images", `${offeringName || "offering"}-${attachmentName(payload.offering_image_attachment) || "image"}`) ||
    attachmentDataUrl(payload.offering_image_attachment) ||
    requireString(payload.solution_image_url || solutionRow?.solution_image_url);
  const mergedPayload = {
    ...originalPayload,
    ...payload,
    service_cost: serviceCostParts.value,
    service_cost_unit: serviceCostParts.unit,
    solution_image_url: nextSolutionImageUrl || requireString(payload.solution_image_url || originalPayload.solution_image_url),
    service_brochure_url: nextServiceBrochureUrl || requireString(payload.service_brochure_url || originalPayload.service_brochure_url),
    product_brochure_url: nextProductBrochureUrl || requireString(payload.product_brochure_url || originalPayload.product_brochure_url),
    knowledge_content_url: nextKnowledgeContentUrl || requireString(payload.knowledge_content_url || originalPayload.knowledge_content_url),
    knowledge_video_url: requireString(payload.knowledge_video_url || originalPayload.knowledge_video_url),
    knowledge_document_url: requireString(payload.knowledge_document_url || originalPayload.knowledge_document_url),
  };
  const rawPayload = {
    ...(offering.raw_payload && typeof offering.raw_payload === "object" ? offering.raw_payload as Record<string, unknown> : {}),
    payload: mergedPayload,
    last_manual_edit: {
      updated_by: actorEmail,
      updated_at: nowIso,
      payload: mergedPayload,
      manual_fields: [],
    },
  };

  const traderPatch = {
    organisation_name: organizationName || null,
    trader_name: requireString(traderRow?.trader_name || organizationName) || null,
    email: submitterEmail || null,
    mobile: submitterPhone || null,
    poc_name: submitterName || null,
  };
  const { error: traderUpdateError } = await adminClient
    .from("traders")
    .update(traderPatch)
    .eq("trader_id", requireString(offering.trader_id));
  if (traderUpdateError) throw new Error(traderUpdateError.message);

  const solutionPatch = {
    solution_name: solutionName,
    about_solution_html: solutionHtml,
    about_solution_text: stripHtml(solutionHtml),
    solution_image_url: nextSolutionImageUrl || null,
    raw_payload: rawPayload,
  };
  const { error: solutionUpdateError } = await adminClient
    .from("solutions")
    .update(solutionPatch)
    .eq("solution_id", requireString(offering.solution_id));
  if (solutionUpdateError) throw new Error(solutionUpdateError.message);

  const offeringPatch = {
    offering_name: offeringName,
    offering_category: offeringCategory,
    offering_group: offeringGroup,
    offering_type: offeringType,
    domain_6m: classifyOfferingByRules({
      offering_name: offeringName,
      offering_group: offeringGroup,
      offering_type: offeringType,
      offering_category: offeringCategory,
      tags,
      languages,
      geographies,
      about_offering_text: offeringSearchDescription,
      contact_details: contactDetails,
    }, {
      solution_name: solutionName,
      about_solution_text: solutionSearchDescription,
    }).sixMSignals.join(", ") || null,
    tags,
    languages,
    geographies,
    geographies_raw: geographies.join("; "),
    about_offering_html: offeringHtml,
    about_offering_text: stripHtml(offeringHtml),
    trainer_name: requireString(payload.trainer_name || originalPayload.trainer_name || offering.trainer_name) || null,
    trainer_email: requireString(payload.trainer_email || originalPayload.trainer_email || offering.trainer_email).toLowerCase() || null,
    trainer_phone: requireString(payload.trainer_phone || originalPayload.trainer_phone || offering.trainer_phone) || null,
    trainer_details_html: normalizeRichText(payload.trainer_details_text || originalPayload.trainer_details_text || offering.trainer_details_text),
    trainer_details_text: stripHtml(normalizeRichText(payload.trainer_details_text || originalPayload.trainer_details_text || offering.trainer_details_text)),
    duration: [requireString(payload.duration || originalPayload.duration), requireString(payload.duration_unit || originalPayload.duration_unit)].filter(Boolean).join(" ") || requireString(offering.duration) || null,
    prerequisites: requireString(payload.prerequisites || originalPayload.prerequisites || offering.prerequisites) || null,
    service_cost: serviceCost || null,
    support_post_service: requireString(payload.support_post_service || originalPayload.support_post_service || offering.support_post_service) || null,
    support_post_service_cost: requireString(payload.support_post_service_cost || originalPayload.support_post_service_cost || offering.support_post_service_cost) || null,
    delivery_mode: requireString(payload.delivery_mode || originalPayload.delivery_mode || offering.delivery_mode) || null,
    certification_offered: requireString(payload.certification_offered || originalPayload.certification_offered || offering.certification_offered) || null,
    cost_remarks: requireString(payload.cost_remarks || originalPayload.cost_remarks || offering.cost_remarks) || null,
    location_availability: locationAvailability || null,
    grade_capacity: requireString(payload.grade_capacity || originalPayload.grade_capacity || offering.grade_capacity) || null,
    product_cost: productCost || null,
    lead_time: requireString(payload.lead_time || originalPayload.lead_time || offering.lead_time) || null,
    support_details: requireString(payload.support_details || originalPayload.support_details || offering.support_details) || null,
    service_brochure_url: nextServiceBrochureUrl || null,
    product_brochure_url: nextProductBrochureUrl || null,
    knowledge_content_url: nextKnowledgeContentUrl || null,
    gre_link: requireString(payload.gre_link || offering.gre_link) || null,
    contact_details: contactDetails || requireString(originalPayload.contact_details || offering.contact_details) || null,
    search_document: buildSearchDocument([
      solutionName,
      offeringName,
      offeringCategory,
      offeringGroup,
      offeringType,
      tags,
      languages,
      geographies,
      offeringDescription,
      offeringSearchDescription,
      solutionDescription,
      solutionSearchDescription,
      organizationName,
      contactDetails,
    ]),
    raw_payload: rawPayload,
    source_row_signature: stableRowSignature(rawPayload),
    updated_at: nowIso,
  };
  const manualFields = Object.keys(offeringPatch).filter((key) => {
    if (key === "raw_payload" || key === "source_row_signature" || key === "search_document" || key === "domain_6m") return false;
    return String(offeringPatch[key as keyof typeof offeringPatch] ?? "") !== String(offering[key as keyof typeof offering] ?? "");
  });
  if (manualFields.length) {
    rawPayload.last_manual_edit = {
      ...(rawPayload.last_manual_edit as Record<string, unknown>),
      manual_fields: manualFields,
    };
    offeringPatch.source_row_signature = stableRowSignature(rawPayload);
  }
  const { error: offeringUpdateError } = await adminClient
    .from("offerings")
    .update(offeringPatch)
    .eq("offering_id", normalizedOfferingId);
  if (offeringUpdateError) throw new Error(offeringUpdateError.message);

  const solutionFieldsChanged = Object.entries(solutionPatch).some(([key, value]) => {
    if (key === "raw_payload") return false;
    return JSON.stringify(value ?? null) !== JSON.stringify(solutionRow?.[key] ?? null);
  });
  const traderFieldsChanged = Object.entries(traderPatch).some(([key, value]) =>
    JSON.stringify(value ?? null) !== JSON.stringify(traderRow?.[key] ?? null)
  );
  const hasGreRelevantChanges = manualFields.length > 0 || solutionFieldsChanged || traderFieldsChanged;
  let greUpdatePending = false;
  if (hasGreRelevantChanges) {
    const { data: syncLink, error: syncLinkError } = await adminClient
      .from("gre_solution_links")
      .select("local_offering_id, upload_state, gre_solution_id, gre_product_id, gre_sku_id, gre_channel_product_id, gre_status_summary, verified_at")
      .eq("local_offering_id", normalizedOfferingId)
      .maybeSingle();
    if (syncLinkError) throw new Error(`Local edit was saved, but the GRE sync state could not be checked: ${syncLinkError.message}`);
    if (syncLink && (syncLink.upload_state === "synced" || syncLink.upload_state === "update_pending")) {
      const previousSummary = syncLink.gre_status_summary && typeof syncLink.gre_status_summary === "object"
        ? syncLink.gre_status_summary as Record<string, unknown>
        : {};
      const { error: markPendingError } = await adminClient
        .from("gre_solution_links")
        .update({
          upload_state: "update_pending",
          manual_review_reason: "The GramEEE solution was edited after its last verified GRE sync. Delete the previous GRE record before recreating it.",
          gre_status_summary: {
            ...previousSummary,
            localEditPending: true,
            localEditedAt: nowIso,
            previousVerifiedAt: syncLink.verified_at || null,
          },
          uploaded_by_email: actorEmail,
        })
        .eq("local_offering_id", normalizedOfferingId);
      if (markPendingError) throw new Error(`Local edit was saved, but GRE update-pending status could not be recorded: ${markPendingError.message}`);
      await logGreSyncEvent({
        localOfferingId: normalizedOfferingId,
        action: "local_edit",
        step: "marked_update_pending",
        httpStatus: 200,
        greIds: {
          solutionId: parseNumber(syncLink.gre_solution_id, 0) || null,
          productId: parseNumber(syncLink.gre_product_id, 0) || null,
          skuId: parseNumber(syncLink.gre_sku_id, 0) || null,
          channelProductId: parseNumber(syncLink.gre_channel_product_id, 0) || null,
        },
        verificationResult: { changedFields: manualFields, solutionFieldsChanged, traderFieldsChanged },
        actorEmail,
      });
      greUpdatePending = true;
    }
  }

  const refreshedOffering = {
    ...offering,
    ...offeringPatch,
    offering_id: normalizedOfferingId,
    solution_id: requireString(offering.solution_id),
    trader_id: requireString(offering.trader_id),
  };
  const refreshedSolution = {
    ...(solutionRow && typeof solutionRow === "object" ? solutionRow : {}),
    ...solutionPatch,
    solution_id: requireString(offering.solution_id),
    trader_id: requireString(offering.trader_id),
  };
  const refreshedTrader = {
    ...(traderRow && typeof traderRow === "object" ? traderRow : {}),
    ...traderPatch,
    trader_id: requireString(offering.trader_id),
  };
  await enrichOfferingIntelligence(refreshedOffering, refreshedSolution, refreshedTrader, defaultAiProvider || "openrouter");
  await invalidateAskGreSearchCache();

  return {
    ok: true,
    greUpdatePending,
    message: greUpdatePending
      ? "Local solution updated. GRE Update Pending until the previous GRE record is deleted and the edited solution is resynced."
      : "Local solution updated in Supabase.",
  };
}

async function getLocalSolutionDetail(offeringId: string) {
  const normalizedOfferingId = requireString(offeringId);
  if (!normalizedOfferingId) throw new Error("Offering ID is required.");

  const { data: offering, error } = await adminClient
    .from("offerings")
    .select("*, solution:solutions(*), trader:traders(*)")
    .eq("offering_id", normalizedOfferingId)
    .maybeSingle();
  if (error) throw new Error(error.message);
  if (!offering) throw new Error("Local solution offering not found.");
  if (requireString(offering.publish_status) !== "MIS Published") {
    throw new Error("Only locally managed MIS offerings can be opened here.");
  }
  if (!normalizedOfferingId.startsWith("MIS-OFFERING-")) {
    throw new Error("This offering is not a local platform offering.");
  }

  return { ok: true, offering };
}

async function getLocalNeedDetail(needId: string) {
  const normalizedNeedId = requireString(needId);
  if (!normalizedNeedId) throw new Error("Need ID is required.");

  const { data: need, error } = await adminClient
    .from("gre_mis_needs")
    .select("*")
    .eq("id", normalizedNeedId)
    .maybeSingle();
  if (error) throw new Error(error.message);
  if (!need) throw new Error("Local need not found.");
  if (requireString(need.source_kind) !== "shared_form_submission") {
    throw new Error("This need is not a local platform need.");
  }

  return { ok: true, need };
}

async function deleteLocalSolution(offeringId: string) {
  const normalizedOfferingId = requireString(offeringId);
  if (!normalizedOfferingId) throw new Error("Offering ID is required.");
  const { data: offering, error } = await adminClient
    .from("offerings")
    .select("offering_id, solution_id, publish_status")
    .eq("offering_id", normalizedOfferingId)
    .maybeSingle();
  if (error) throw new Error(error.message);
  if (!offering) throw new Error("Local solution offering not found.");
  if (requireString(offering.publish_status) !== "MIS Published") {
    throw new Error("Only locally managed MIS offerings can be deleted here.");
  }

  const solutionId = requireString(offering.solution_id);
  const { error: deleteOfferingError } = await adminClient
    .from("offerings")
    .delete()
    .eq("offering_id", normalizedOfferingId);
  if (deleteOfferingError) throw new Error(deleteOfferingError.message);

  const { count, error: countError } = await adminClient
    .from("offerings")
    .select("offering_id", { count: "exact", head: true })
    .eq("solution_id", solutionId);
  if (countError) throw new Error(countError.message);
  if (!count) {
    const { error: deleteSolutionError } = await adminClient
      .from("solutions")
      .delete()
      .eq("solution_id", solutionId);
    if (deleteSolutionError) throw new Error(deleteSolutionError.message);
  }
  await invalidateAskGreSearchCache();

  return {
    ok: true,
    message: "Local solution deleted from Supabase.",
  };
}

async function applyNeedOverride(
  needId: string,
  patchInput: Record<string, unknown>,
  conflictNote: string,
  resolveConflict: boolean,
  actorEmail: string,
) {
  const patch: Record<string, unknown> = {};
  const allowed = new Set([
    "override_thematic_area",
    "override_application_area",
    "override_need_kind",
    "override_service_kind",
    "override_keywords",
    "override_6m_signals",
    "override_summary",
  ]);

  Object.entries(patchInput || {}).forEach(([key, value]) => {
    if (!allowed.has(key)) return;
    if (key === "override_keywords" || key === "override_6m_signals") {
      patch[key] = asStringArray(value);
    } else {
      patch[key] = requireString(value) || null;
    }
  });

  if (!Object.keys(patch).length) throw new Error("No override values were provided.");

  patch.override_source = "puter_review";
  patch.override_conflict_note = requireString(conflictNote) || null;
  patch.override_updated_at = new Date().toISOString();
  patch.override_updated_by = actorEmail;
  patch.ai_validation_status = resolveConflict ? "ready" : "flagged";
  patch.ai_validation_flags = resolveConflict ? [] : ["manual_override_partial"];
  patch.ai_enrichment_status = resolveConflict ? "ready" : "ready_flagged";

  const { error } = await adminClient
    .from("gre_mis_needs")
    .update(patch)
    .eq("id", needId);
  if (error) throw new Error(error.message);

  await adminClient.from("gre_mis_need_updates").insert({
    need_id: needId,
    update_type: "manual_classification_override",
    note: requireString(conflictNote) || `Manual classification override applied by ${actorEmail}.`,
    created_by_email: actorEmail,
  });

  return { ok: true };
}

async function resolveCuratorId(curatorName: string) {
  const normalized = requireString(curatorName);
  if (!normalized) return null;
  const cleanName = normalizeComparable(
    normalized
      .replace(/\([^)]*\)/g, " ")
      .replace(/\b(admin|moderator|curator)\b/gi, " ")
      .replace(/\s+/g, " ")
      .trim(),
  );
  const { data, error } = await adminClient
    .from("gre_mis_curators")
    .select("id, display_name, email")
    .eq("is_active", true);
  if (error) throw new Error(error.message);
  const rows = (data || []) as Record<string, unknown>[];
  const tokens = cleanName.split(/\s+/).filter((token) => token.length > 1);
  const scored = rows
    .map((row) => {
      const display = normalizeComparable(row.display_name);
      const email = requireString(row.email).toLowerCase();
      let score = 0;
      if (display === cleanName) score = 100;
      else if (display && cleanName && (display.includes(cleanName) || cleanName.includes(display))) score = 85;
      else if (tokens.length && tokens.every((token) => display.includes(token))) score = 75;
      else if (tokens.length && email && tokens.some((token) => email.startsWith(token))) score = 65;
      return { row, score };
    })
    .filter((item) => item.score > 0)
    .sort((left, right) => right.score - left.score);
  if (!scored.length) return null;
  const [best, second] = scored;
  if (best.score >= 75 || best.score > (second?.score || 0)) return requireString(best.row.id) || null;
  return null;
}

function buildNeedNotes(curationCallDetails: string, solutionsShared: string) {
  return [curationCallDetails, solutionsShared ? `Solutions Shared: ${solutionsShared}` : ""]
    .filter(Boolean)
    .join("\n\n")
    .trim();
}

const suggestedQuestionsHeading = "Suggested Questions to Seeker";

function buildSuggestedQuestionSection(questions: string[]) {
  const rows = questions
    .map((question) => requireString(question).replace(/\s+/g, " ").trim())
    .filter(Boolean)
    .slice(0, 5)
    .map((question, index) => `${index + 1}. ${question}`);
  if (!rows.length) return "";
  return `${suggestedQuestionsHeading}\n${rows.join("\n")}`.trim();
}

function mergeSuggestedQuestionSection(existingNotes: string, suggestedSection: string) {
  const cleanExisting = requireString(existingNotes).replace(/\r/g, "").trim();
  const cleanSuggested = requireString(suggestedSection).trim();
  if (!cleanSuggested) return cleanExisting;
  const pattern = new RegExp(`${suggestedQuestionsHeading}[\\s\\S]*?(?=\\n\\n[^\\n]|$)`, "i");
  if (pattern.test(cleanExisting)) {
    return cleanExisting.replace(pattern, cleanSuggested).trim();
  }
  return [cleanSuggested, cleanExisting].filter(Boolean).join("\n\n").trim();
}

function removeSuggestedQuestionSection(existingNotes: string) {
  const cleanExisting = requireString(existingNotes).replace(/\r/g, "").trim();
  if (!cleanExisting) return "";
  const pattern = new RegExp(`${suggestedQuestionsHeading}[\\s\\S]*?(?=\\n\\n[^\\n]|$)`, "i");
  return cleanExisting.replace(pattern, "").replace(/\n{3,}/g, "\n\n").trim();
}

function appendSharedSolutionToCurationNotes(existingNotes: string, offeringName: string, providerName: string, viewLink: string) {
  const cleanExisting = requireString(existingNotes).replace(/\r/g, "").trim();
  const normalizedOffering = requireString(offeringName);
  const normalizedProvider = requireString(providerName);
  const normalizedLink = requireString(viewLink);
  const entryText = [normalizedOffering, normalizedProvider, normalizedLink].filter(Boolean).join(" : ");
  if (!normalizedOffering && !normalizedProvider) return cleanExisting;
  if (cleanExisting.includes(entryText)) return cleanExisting;

  const header = "Solutions Shared";
  const linePattern = new RegExp(`${header}\\n((?:\\d+\\. .*\\n?)*)`, "i");
  const match = cleanExisting.match(linePattern);
  let existingLines: string[] = [];
  let rest = "";

  if (match) {
    existingLines = match[1].split("\n").map((l) => l.trim()).filter(Boolean);
    rest = cleanExisting.replace(match[0], "").trim();
  }

  const isDuplicate = existingLines.some((l) => l.toLowerCase().includes(entryText.toLowerCase()));
  if (!isDuplicate) {
    existingLines.push(`${existingLines.length + 1}. ${entryText}`);
  }

  const section = `${header}\n${existingLines.join("\n")}`;
  const other = match ? rest : cleanExisting;
  return [other, section].filter(Boolean).join("\n\n").trim();
}

function buildRuleBasedSuggestedQuestions(need: Record<string, unknown>) {
  const thematicArea = requireString((need as Record<string, unknown>).submitted_thematic_area) || requireString(need.ai_thematic_area) || "this need";
  const needType = requireString((need as Record<string, unknown>).submitted_offering_type) || requireString(need.ai_service_kind) || "support";
  const deployment = asStringArray((need as Record<string, unknown>).deployment_locations).join(", ") || [requireString(need.district), requireString(need.state)].filter(Boolean).join(", ") || "the target location";
  return uniqueStrings([
    `Which exact locations in ${deployment} should we prioritize first, and how many sites or habitations are involved?`,
    `What is the current pain point with ${thematicArea}, and what outcome would make this need feel solved for the community?`,
    `What affordability range or budget constraint should we keep in mind before we shortlist ${needType} options?`,
    `Who will operate and maintain the solution locally, and what village-level capacity already exists for upkeep?`,
    `What scale do you want to reach in the next 3 to 12 months, and what constraints could slow adoption across smaller settlements?`,
  ]).slice(0, 5);
}

async function saveSuggestedQuestionsForNeed(
  needId: string,
  questionsInput: unknown,
  actorEmail: string,
  sourceLabel: string,
) {
  const { data: need, error } = await adminClient
    .from("gre_mis_needs")
    .select("*")
    .eq("id", needId)
    .single();
  if (error || !need) throw new Error(error?.message || "Need not found.");
  if (requireString(need.approval_status) === "pending_admin") {
    throw new Error("Suggested questions can be saved only for approved needs.");
  }

  const questions = uniqueStrings(asStringArray(questionsInput))
    .map((question) => requireString(question).replace(/^\d+[\).\s-]*/, "").trim())
    .filter((question) => question.length >= 12)
    .slice(0, 5);
  if (!questions.length) {
    throw new Error("No valid suggested questions were provided.");
  }

  const suggestedSection = buildSuggestedQuestionSection(questions);
  const mergedNotes = mergeSuggestedQuestionSection(requireString(need.curation_notes), suggestedSection);
  const { error: updateError } = await adminClient
    .from("gre_mis_needs")
    .update({
      curation_notes: mergedNotes,
      updated_at: new Date().toISOString(),
    })
    .eq("id", needId);
  if (updateError) throw new Error(updateError.message);

  await adminClient.from("gre_mis_need_updates").insert({
    need_id: needId,
    update_type: "suggested_questions_generated",
    note: `Suggested curator questions generated by ${sourceLabel} flow for ${actorEmail}.`,
    created_by_email: actorEmail,
  });

  return {
    ok: true,
    questions,
    curationNotes: mergedNotes,
    message: sourceLabel === "puter"
      ? "Suggested questions from Puter were added to the curation notes."
      : "Suggested questions were added to the curation notes.",
  };
}

async function rejectSuggestedQuestionsForNeed(
  needId: string,
  actorEmail: string,
) {
  const { data: need, error } = await adminClient
    .from("gre_mis_needs")
    .select("*")
    .eq("id", needId)
    .single();
  if (error || !need) throw new Error(error?.message || "Need not found.");

  const nextNotes = removeSuggestedQuestionSection(requireString(need.curation_notes));
  const { error: updateError } = await adminClient
    .from("gre_mis_needs")
    .update({
      curation_notes: nextNotes || null,
      updated_at: new Date().toISOString(),
    })
    .eq("id", needId);
  if (updateError) throw new Error(updateError.message);

  await adminClient.from("gre_mis_need_updates").insert({
    need_id: needId,
    update_type: "suggested_questions_rejected",
    note: `Suggested curator questions were removed by ${actorEmail}.`,
    created_by_email: actorEmail,
  });

  return {
    ok: true,
    curationNotes: nextNotes,
    message: "Suggested questions removed from the curation notes.",
  };
}

async function generateSuggestedQuestionsForNeed(
  needId: string,
  actorEmail: string,
) {
  const { data: need, error } = await adminClient
    .from("gre_mis_needs")
    .select("*")
    .eq("id", needId)
    .single();
  if (error || !need) throw new Error(error?.message || "Need not found.");
  if (requireString(need.approval_status) === "pending_admin") {
    throw new Error("Suggested questions can be generated only for approved needs.");
  }

  const prompt = `You are preparing a curator for a need-assessment call with a rural organisation seeker.

Return valid JSON only in this shape:
{
  "questions": ["", "", "", "", ""]
}

Rules:
- return exactly 5 probing questions
- each question should help clarify the need fast and improve solution matching
- prioritize: deployment context, current pain point, budget/affordability, maintenance/operations, scale and adoption constraints
- keep each question concise and practical
- avoid repeating the need statement back
- do not include numbering in the JSON

Need record:
${JSON.stringify({
    organization_name: need.organization_name,
    state: need.state,
    district: need.district,
    thematic_area: requireString((need as Record<string, unknown>).submitted_thematic_area) || need.ai_thematic_area,
    need_category: requireString((need as Record<string, unknown>).submitted_offering_category) || need.ai_need_kind,
    need_type: requireString((need as Record<string, unknown>).submitted_offering_type) || need.ai_service_kind,
    keywords: asStringArray(need.submitted_keywords),
    curated_need: asStringArray(need.curated_need),
    problem_statement: need.problem_statement,
  }, null, 2)}
`;

  let questions: string[] = [];
  let generationMode = "ai";
  try {
    const ai = await callAiJsonWithOrder(["gemini", "openai"], prompt);
    questions = uniqueStrings(asStringArray(ai.questions))
      .map((question) => requireString(question).replace(/^\d+[\).\s-]*/, "").trim())
      .filter((question) => question.length >= 12)
      .slice(0, 5);
    if (questions.length < 5) {
      throw new Error("AI did not return enough suggested questions.");
    }
  } catch {
    questions = buildRuleBasedSuggestedQuestions(need);
    generationMode = "rules";
  }

  const saved = await saveSuggestedQuestionsForNeed(
    needId,
    questions,
    actorEmail,
    generationMode,
  );
  return {
    ...saved,
    message: generationMode === "ai"
      ? "Suggested questions were added to the curation notes."
      : "Suggested questions were added using the fallback question generator.",
  };
}

function parseGreInboundWorkbookRows(buffer: ArrayBuffer) {
  return readWorkbookRows(buffer)
    .map((row) => ({
      request_id: requireString(row["Request Id"]),
      organization_name: requireString(row["Seeker Organisation"]),
      website: requireString(row.Website),
      contact_person: requireString(row["Contact Person"]),
      designation: requireString(row.Designation),
      seeker_phone: requireString(row["Phone Number"]),
      seeker_email: requireString(row.Email).toLowerCase(),
      requested_on: parseWorkbookDate(row["Requested On"]),
      problem_statement: requireString(row.Request),
      state: requireString(row["Solution Needed in State"]),
      district: requireString(row["Solution Needed in District"]),
      status: requireString(row.Status),
      internal_status: requireString(row["Internal Status"]),
      curator_name: requireString(row["Curator Assigned"]),
      curation_call_date: parseWorkbookDate(row["Curation Call Date"])?.slice(0, 10) || null,
      curation_age_days: parseNumber(row["Curation Age"], 0),
      curation_call_details: requireString(row["Curation Call Details"]),
      curated_need: asStringArray(String(row["Curated Need of Service Seeker"] || "").replaceAll(",", ";")),
      demand_broadcast_needed: parseBoolean(row["Demand Broadcast Needed"]),
      solutions_shared_count: parseNumber(row["Solutions Shared Count"], 0),
      solutions_shared: requireString(row["Solutions Shared"]),
      invited_providers_count: parseNumber(row["Invited Providers Count"], 0),
      invited_providers: requireString(row["Invited Providers"]),
      funding_mechanism: rowValue(row, [
        "Funding Mechanism",
        "Capture Outcome - Funding Mechanism",
        "Outcome Funding Mechanism",
        "Funding mechanism",
      ]),
      seeker_provider_agreement: rowValue(row, [
        "Seeker / Provider Agreement",
        "Seeker/Provider Agreement",
        "Capture Outcome - Seeker / Provider Agreement",
        "Seeker Provider Agreement",
      ]),
      solution_deployment_status: rowValue(row, [
        "Solution Deployment Status",
        "Capture Outcome - Solution Deployment Status",
        "Deployment Status",
      ]),
      closure_date: rowDateValue(row, [
        "Closure Date",
        "Capture Outcome - Closure Date",
        "Closed On",
      ]),
      feedback_about_seeker: rowValue(row, [
        "Feedback about Seeker",
        "Feedback About Seeker",
        "Seeker Feedback",
      ]),
      feedback_about_provider: rowValue(row, [
        "Feedback about Provider",
        "Feedback About Provider",
        "Provider Feedback",
      ]),
    }))
    .filter((row) => row.request_id);
}

function normalizeTraderRowForChatbot(row: Record<string, unknown>) {
  return {
    trader_id: String(row.TraderId || "").trim(),
    trader_name: normalizeCell(row.TraderName),
    organisation_name: normalizeCell(row.TraderOrganisation),
    mobile: normalizeCell(row.TraderMobile),
    email: normalizeCell(row.TraderMail),
    poc_name: normalizeCell(row.TraderPOC),
    tenant_id: normalizeCell(row.TraderTenantId),
    profile_id: normalizeCell(row.TraderProfileId),
    description: normalizeCell(row.TraderDescription),
    short_description: normalizeCell(row.TraderShortDescription),
    tagline: normalizeCell(row.TraderTagLine),
    website: normalizeCell(row.TraderWebsite),
    created_at_source: normalizeCell(row.TraderCreatedDate),
    association_status: normalizeCell(row.TraderAssociationStatus),
    raw_payload: row,
  };
}

function normalizeSolutionRowForChatbot(row: Record<string, unknown>) {
  return {
    solution_id: String(row.SolutionId || "").trim(),
    trader_id: normalizeCell(row.TraderId),
    solution_name: normalizeCell(row.SolutionName),
    solution_status: normalizeCell(row.SolutionStatus),
    publish_status: normalizeCell(row.SolutionPublishStatus),
    created_at_source: normalizeCell(row.SolutionCreationDate),
    about_solution_html: normalizeCell(row.AboutSolution),
    about_solution_text: stripHtml(normalizeCell(row.AboutSolution)),
    solution_image_url: rowValue(row, ["SolutionImage", "Solution Image", "Solution Image URL", "Solution Image Url"]) || null,
    raw_payload: row,
  };
}

function normalizeOfferingRowForChatbot(row: Record<string, unknown>) {
  const aboutOfferingHtml = normalizeCell(row.AboutOffering);
  const trainerDetailsHtml = normalizeCell(row["Trainer Details"]);
  const valuechains = splitLooseList(normalizeCell(row.Valuechains));
  const applications = splitLooseList(normalizeCell(row.Applications));
  const tags = splitLooseList(normalizeCell(row.Tags));
  const languages = normalizeLanguageArray(splitLooseList(normalizeCell(row.Languages)));
  const geographiesRaw = normalizeCell(row.Geographies);
  const geographies = splitGeographies(geographiesRaw);

  return {
    offering_id: String(row.OfferingId || "").trim().replace(/\.0$/, ""),
    solution_id: normalizeCell(row.SolutionId),
    trader_id: normalizeCell(row.TraderId),
    offering_name: normalizeCell(row.OfferingName),
    publish_status: normalizeCell(row.OfferingPublishStatus),
    created_at_source: normalizeCell(row.OfferingCreationDate),
    offering_category: normalizeCell(row.OfferingCategory),
    offering_group: normalizeCell(row.OfferingGroup),
    offering_type: normalizeCell(row.OfferingType),
    domain_6m: normalizeCell(row["6M"]),
    primary_valuechain_id: normalizeCell(row.PrimaryValuechainId),
    primary_valuechain: normalizeCell(row.PrimaryValuechain),
    primary_application_id: normalizeCell(row.PrimaryApplicationId),
    primary_application: normalizeCell(row.PrimaryApplication),
    valuechains,
    applications,
    tags,
    languages,
    geographies,
    geographies_raw: geographiesRaw,
    about_offering_html: aboutOfferingHtml,
    about_offering_text: stripHtml(aboutOfferingHtml),
    audience: normalizeCell(row["Who Can avail it"]),
    trainer_name: normalizeCell(row["Trainer Name"]),
    trainer_email: normalizeCell(row["Trainer Email Address"]),
    trainer_phone: normalizeCell(row["Trainer Phone Number"]),
    trainer_details_html: trainerDetailsHtml,
    trainer_details_text: stripHtml(trainerDetailsHtml),
    duration: normalizeCell(row.Duration),
    prerequisites: normalizeCell(row["Prerequisites - Participants and Training"]),
    service_cost: normalizeCell(row["Cost (Service)"]),
    support_post_service: normalizeCell(row["Support post Service"]),
    support_post_service_cost: normalizeCell(row["Support post Service Cost"]),
    delivery_mode: normalizeCell(row["Is it offered - Online or Offline"]),
    certification_offered: normalizeCell(row["Certification Offered"]),
    cost_remarks: normalizeCell(row["Remarks on Cost"]),
    location_availability: normalizeCell(row["Location Availability"]),
    service_brochure_url: rowValue(row, ["Service offering Brochure", "Service Offering Brochure", "Service Brochure", "ServiceBrochure"]) || null,
    grade_capacity: normalizeCell(row["Grade/Capacity"]),
    product_cost: normalizeCell(row["Cost (Product)"]),
    lead_time: normalizeCell(row["Lead Time"]),
    support_details: normalizeCell(row.Support),
    product_brochure_url: rowValue(row, ["Product Brochure", "Product Brochure URL", "Product Brochure Url", "ProductBrochure"]) || null,
    knowledge_content_url: rowValue(row, ["Knowledge Offering Content", "Knowledge Content URL", "Knowledge Content Url", "Knowledge Offering Content URL", "Knowledge Offering Content Url", "KnowledgeContent"]) || null,
    contact_details: normalizeCell(row["Contact Details"]),
    gre_link: rowValue(row, ["Offering Link on GRE", "GRE Link", "Offering GRE Link", "Offering Link", "OfferingLinkOnGRE"]) || null,
    source_row_signature: stableRowSignature(row),
    raw_payload: row,
  };
}

function dedupeRowsById<T extends Record<string, unknown>>(rows: T[], key: keyof T) {
  const map = new Map<string, T>();
  rows.forEach((row) => {
    const id = String(row[key] ?? "").trim();
    if (id) map.set(id, row);
  });
  return [...map.values()];
}

function buildChatbotImportBundle(solutionBuffer: ArrayBuffer, traderBuffer: ArrayBuffer) {
  const solutionRows = solutionBuffer.byteLength ? readWorkbookRows(solutionBuffer) : [];
  const traderRows = traderBuffer.byteLength ? readWorkbookRows(traderBuffer) : [];
  return {
    traders: dedupeRowsById(traderRows.map(normalizeTraderRowForChatbot), "trader_id"),
    solutions: dedupeRowsById(solutionRows.map(normalizeSolutionRowForChatbot), "solution_id"),
    offerings: dedupeRowsById(solutionRows.map(normalizeOfferingRowForChatbot), "offering_id"),
    stats: {
      solutionRows: solutionRows.length,
      traderRows: traderRows.length,
    },
  };
}

async function reconcileMappedGreSolutionsForImport(bundle: {
  traders: Record<string, unknown>[];
  solutions: Record<string, unknown>[];
  offerings: Record<string, unknown>[];
  stats: { solutionRows: number; traderRows: number };
}) {
  const incomingGreSolutionIds = uniqueStrings([
    ...bundle.solutions.map((row) => requireString(row.solution_id)),
    ...bundle.offerings.map((row) => requireString(row.solution_id)),
  ]).filter((id) => /^\d+$/.test(id));
  if (!incomingGreSolutionIds.length) return bundle;

  const { data: syncedLinks, error: syncedLinksError } = await adminClient
    .from("gre_solution_links")
    .select("local_offering_id, local_solution_id, gre_solution_id, upload_state")
    .in("upload_state", ["synced", "update_pending"]);
  if (syncedLinksError) throw new Error(`Could not reconcile GRE solution mappings: ${syncedLinksError.message}`);
  const incomingGreSolutionIdSet = new Set(incomingGreSolutionIds);
  const links = (syncedLinks || []).filter((link) => incomingGreSolutionIdSet.has(String(link.gre_solution_id ?? "").trim()));
  if (!links.length) return bundle;

  const linkByGreSolutionId = new Map(
    links.map((link) => [String(link.gre_solution_id ?? "").trim(), link]),
  );
  const localSolutionIds = uniqueStrings(links.map((link) => requireString(link.local_solution_id)));
  const localOfferingIds = uniqueStrings(links.map((link) => requireString(link.local_offering_id)));
  const [localSolutionsResult, localOfferingsResult] = await Promise.all([
    localSolutionIds.length
      ? adminClient.from("solutions").select("*").in("solution_id", localSolutionIds)
      : Promise.resolve({ data: [], error: null }),
    localOfferingIds.length
      ? adminClient.from("offerings").select("*").in("offering_id", localOfferingIds)
      : Promise.resolve({ data: [], error: null }),
  ]);
  if (localSolutionsResult.error) throw new Error(localSolutionsResult.error.message);
  if (localOfferingsResult.error) throw new Error(localOfferingsResult.error.message);
  const localSolutionById = new Map(
    (localSolutionsResult.data || []).map((row) => [requireString(row.solution_id), row]),
  );
  const localOfferingById = new Map(
    (localOfferingsResult.data || []).map((row) => [requireString(row.offering_id), row]),
  );
  const importedAt = new Date().toISOString();

  const solutions = bundle.solutions.map((row) => {
    const greSolutionId = requireString(row.solution_id);
    const link = linkByGreSolutionId.get(greSolutionId);
    if (!link) return row;
    const localSolutionId = requireString(link.local_solution_id);
    const localSolution = localSolutionById.get(localSolutionId) as Record<string, unknown> | undefined;
    const localRawPayload = localSolution?.raw_payload;
    if (link.upload_state === "update_pending" && localSolution) {
      return {
        ...row,
        ...localSolution,
        solution_id: localSolutionId,
        solution_status: "Approved in MIS",
        publish_status: "MIS Published",
        raw_payload: {
          ...((localRawPayload && typeof localRawPayload === "object") ? localRawPayload : {}),
          gre_import_snapshot: row.raw_payload || null,
          gre_imported_at: importedAt,
          gre_solution_id: greSolutionId,
          gre_update_pending: true,
        },
      };
    }
    return {
      ...row,
      solution_id: localSolutionId,
      solution_status: "Approved in MIS",
      publish_status: "MIS Published",
      solution_image_url: requireString(row.solution_image_url) || requireString(localSolution?.solution_image_url) || null,
      raw_payload: {
        ...((row.raw_payload && typeof row.raw_payload === "object") ? row.raw_payload : {}),
        ...((localRawPayload && typeof localRawPayload === "object") ? localRawPayload : {}),
        gre_import_snapshot: row.raw_payload || null,
        gre_imported_at: importedAt,
        gre_solution_id: greSolutionId,
      },
    };
  });

  const offerings = bundle.offerings.map((row) => {
    const greSolutionId = requireString(row.solution_id);
    const link = linkByGreSolutionId.get(greSolutionId);
    if (!link) return row;
    const localSolutionId = requireString(link.local_solution_id);
    const localOfferingId = requireString(link.local_offering_id);
    const localOffering = localOfferingById.get(localOfferingId) as Record<string, unknown> | undefined;
    const localRawPayload = localOffering?.raw_payload;
    if (link.upload_state === "update_pending" && localOffering) {
      return {
        ...row,
        ...localOffering,
        offering_id: localOfferingId,
        solution_id: localSolutionId,
        publish_status: "MIS Published",
        raw_payload: {
          ...((localRawPayload && typeof localRawPayload === "object") ? localRawPayload : {}),
          gre_import_snapshot: row.raw_payload || null,
          gre_imported_at: importedAt,
          gre_solution_id: greSolutionId,
          gre_offering_id: requireString(row.offering_id),
          gre_update_pending: true,
        },
      };
    }
    return {
      ...row,
      offering_id: localOfferingId,
      solution_id: localSolutionId,
      publish_status: "MIS Published",
      service_brochure_url: requireString(row.service_brochure_url) || requireString(localOffering?.service_brochure_url) || null,
      product_brochure_url: requireString(row.product_brochure_url) || requireString(localOffering?.product_brochure_url) || null,
      knowledge_content_url: requireString(row.knowledge_content_url) || requireString(localOffering?.knowledge_content_url) || null,
      raw_payload: {
        ...((row.raw_payload && typeof row.raw_payload === "object") ? row.raw_payload : {}),
        ...((localRawPayload && typeof localRawPayload === "object") ? localRawPayload : {}),
        gre_import_snapshot: row.raw_payload || null,
        gre_imported_at: importedAt,
        gre_solution_id: greSolutionId,
        gre_offering_id: requireString(row.offering_id),
      },
    };
  });

  return {
    ...bundle,
    solutions: dedupeRowsById(solutions, "solution_id"),
    offerings: dedupeRowsById(offerings, "offering_id"),
  };
}

async function applyChatbotImportBundle(
  bundle: {
    traders: Record<string, unknown>[];
    solutions: Record<string, unknown>[];
    offerings: Record<string, unknown>[];
    stats: { solutionRows: number; traderRows: number };
  },
  fileNames: { solutionFileName: string; traderFileName: string },
  provider: string,
  skipEnrichment = false,
) {
  bundle = await reconcileMappedGreSolutionsForImport(bundle);
  const { data: importRow, error: importError } = await adminClient
    .from("data_imports")
    .insert({
      solution_file_name: fileNames.solutionFileName,
      trader_file_name: fileNames.traderFileName,
      status: "running",
      source_solution_rows: bundle.stats.solutionRows,
      source_trader_rows: bundle.stats.traderRows,
    })
    .select("id")
    .single();
  if (importError) throw new Error(importError.message);

  const importId = importRow.id;
  const importTouchedAt = new Date().toISOString();
  const offeringIds = bundle.offerings.map((row) => requireString(row.offering_id)).filter(Boolean);
  const offeringIdSet = new Set(offeringIds);
  const { data: offeringIdentityRows, error: offeringIdentityError } = await adminClient
    .from("offerings")
    .select("offering_id, source_row_signature, ai_enriched_at")
    .limit(10000);
  if (offeringIdentityError) throw new Error(offeringIdentityError.message);
  const existingOfferings = (offeringIdentityRows || []).filter((row) => offeringIdSet.has(requireString(row.offering_id)));
  const existingOfferingMap = new Map(existingOfferings.map((row) => [requireString(row.offering_id), row]));
  const changedOfferingIds = bundle.offerings
    .filter((row) => {
      const existing = existingOfferingMap.get(requireString(row.offering_id)) as Record<string, unknown> | undefined;
      if (!existing) return true;
      return requireString(existing.source_row_signature) !== requireString(row.source_row_signature) || !existing.ai_enriched_at;
    })
    .map((row) => requireString(row.offering_id));
  const changedExistingOfferingIds = changedOfferingIds.filter((id) => existingOfferingMap.has(id));
  for (const ids of chunkArray(changedExistingOfferingIds, 200)) {
    const { data, error } = await adminClient.from("offerings").select("*").in("offering_id", ids);
    if (error) throw new Error(error.message);
    (data || []).forEach((row) => existingOfferingMap.set(requireString(row.offering_id), row));
  }

  try {
    for (const rows of chunkArray(bundle.traders)) {
      const rowsWithTimestamps = rows.map((row) => ({ ...row, updated_at: importTouchedAt }));
      const { error } = await adminClient.from("traders").upsert(rowsWithTimestamps, { onConflict: "trader_id" });
      if (error) throw new Error(error.message);
    }

    for (const rows of chunkArray(bundle.solutions)) {
      const rowsCleaned = rows.map((row) => {
        const cleanRow = { ...row };
        const rawPayload = cleanRow.raw_payload as Record<string, unknown> | undefined;
        if (rawPayload && typeof rawPayload === "object") {
          const hasAnyColumn = (aliases: string[]) =>
            aliases.some((alias) => Object.prototype.hasOwnProperty.call(rawPayload, alias));
          if (!hasAnyColumn(["SolutionImage", "Solution Image", "Solution Image URL", "Solution Image Url"]))
            delete cleanRow.solution_image_url;
        }
        return { ...cleanRow, updated_at: importTouchedAt };
      });
      const { error } = await adminClient.from("solutions").upsert(rowsCleaned, { onConflict: "solution_id" });
      if (error) throw new Error(error.message);
    }

    const changedOfferings = bundle.offerings.filter((row) => {
      const id = requireString(row.offering_id);
      return id && changedOfferingIds.includes(id);
    });
    if (changedOfferings.length) {
      for (const rows of chunkArray(changedOfferings)) {
        const rowsWithImport = rows.map((row) => {
          const cleanRow = { ...row };
          const rawPayload = cleanRow.raw_payload as Record<string, unknown> | undefined;
          if (rawPayload && typeof rawPayload === "object") {
            const hasAnyColumn = (aliases: string[]) =>
              aliases.some((alias) => Object.prototype.hasOwnProperty.call(rawPayload, alias));
            if (!hasAnyColumn(["Service offering Brochure", "Service Offering Brochure", "Service Brochure", "ServiceBrochure"]))
              delete cleanRow.service_brochure_url;
            if (!hasAnyColumn(["Product Brochure", "Product Brochure URL", "Product Brochure Url", "ProductBrochure"]))
              delete cleanRow.product_brochure_url;
            if (!hasAnyColumn(["Knowledge Offering Content", "Knowledge Content URL", "Knowledge Content Url", "Knowledge Offering Content URL", "Knowledge Offering Content Url", "KnowledgeContent"]))
              delete cleanRow.knowledge_content_url;
            if (!hasAnyColumn(["Offering Link on GRE", "GRE Link", "Offering GRE Link", "Offering Link", "OfferingLinkOnGRE"]))
              delete cleanRow.gre_link;
          }
          const existing = existingOfferingMap.get(requireString(cleanRow.offering_id)) as Record<string, unknown> | undefined;
          if (existing) {
            const existingRawPayload = existing.raw_payload as Record<string, unknown> | undefined;
            const manualFields = (existingRawPayload?.last_manual_edit as Record<string, unknown> | undefined)?.manual_fields as string[] | undefined;
            if (manualFields?.length) {
              for (const field of manualFields) {
                if (Object.prototype.hasOwnProperty.call(existing, field)) {
                  cleanRow[field] = existing[field];
                } else {
                  delete cleanRow[field];
                }
              }
            }
          }
          const rp = cleanRow.raw_payload as Record<string, unknown> | undefined;
          cleanRow.search_document = rp ? buildSearchDocument([
            normalizeCell(rp.SolutionName),
            normalizeCell(rp.OfferingName),
            normalizeCell(rp.OfferingCategory),
            normalizeCell(rp.OfferingGroup),
            normalizeCell(rp.OfferingType),
            normalizeCell(rp["6M"]),
            normalizeCell(rp.PrimaryValuechain),
            normalizeCell(rp.PrimaryApplication),
            splitLooseList(normalizeCell(rp.Valuechains)),
            splitLooseList(normalizeCell(rp.Applications)),
            splitLooseList(normalizeCell(rp.Tags)),
            splitLooseList(normalizeCell(rp.Languages)),
            splitGeographies(normalizeCell(rp.Geographies)),
            stripHtml(normalizeCell(rp.AboutSolution)),
            stripHtml(normalizeCell(rp.AboutOffering)),
            normalizeCell(rp.TraderOrganisation),
          ]) : null;
          return { ...cleanRow, last_import_id: importId, updated_at: importTouchedAt };
        });
        const { error } = await adminClient.from("offerings").upsert(rowsWithImport, { onConflict: "offering_id" });
        if (error) throw new Error(error.message);
      }
    }
    const unchangedOfferingIds = bundle.offerings
      .filter((row) => {
        const id = requireString(row.offering_id);
        return id && !changedOfferingIds.includes(id);
      })
      .map((row) => requireString(row.offering_id));
    if (unchangedOfferingIds.length) {
      for (const ids of chunkArray(unchangedOfferingIds)) {
        const { error } = await adminClient
          .from("offerings")
          .update({ last_import_id: importId, updated_at: importTouchedAt })
          .in("offering_id", ids);
        if (error) throw new Error(error.message);
      }
    }

    if (changedOfferingIds.length && !skipEnrichment) {
      const { data: offeringRows, error: offeringError } = await adminClient
        .from("offerings")
        .select("*")
        .in("offering_id", changedOfferingIds);
      if (offeringError) throw new Error(offeringError.message);

      const solutionIds = uniqueStrings((offeringRows || []).map((row) => requireString(row.solution_id)));
      const traderIds = uniqueStrings((offeringRows || []).map((row) => requireString(row.trader_id)));
      const [{ data: solutionRows, error: solutionError }, { data: traderRows, error: traderError }] = await Promise.all([
        solutionIds.length
          ? adminClient.from("solutions").select("*").in("solution_id", solutionIds)
          : Promise.resolve({ data: [], error: null }),
        traderIds.length
          ? adminClient.from("traders").select("*").in("trader_id", traderIds)
          : Promise.resolve({ data: [], error: null }),
      ]);
      if (solutionError) throw new Error(solutionError.message);
      if (traderError) throw new Error(traderError.message);

      const solutionMap = new Map((solutionRows || []).map((row) => [requireString(row.solution_id), row]));
      const traderMap = new Map((traderRows || []).map((row) => [requireString(row.trader_id), row]));

      for (const offeringRow of offeringRows || []) {
        await enrichOfferingIntelligence(
          offeringRow,
          solutionMap.get(requireString(offeringRow.solution_id)) || null,
          traderMap.get(requireString(offeringRow.trader_id)) || null,
          provider,
        );
      }
    }

    const { error: completeError } = await adminClient
      .from("data_imports")
      .update({
        status: "completed",
        inserted_traders: bundle.traders.length,
        inserted_solutions: bundle.solutions.length,
        inserted_offerings: bundle.offerings.length,
        completed_at: new Date().toISOString(),
      })
      .eq("id", importId);
    if (completeError) throw new Error(completeError.message);

    await invalidateAskGreSearchCache();

    return {
      importId,
      traders: bundle.traders.length,
      solutions: bundle.solutions.length,
      offerings: bundle.offerings.length,
      offeringAiUpdated: skipEnrichment ? 0 : changedOfferingIds.length,
      offeringsChanged: changedOfferingIds.length,
    };
  } catch (error) {
    await adminClient
      .from("data_imports")
      .update({
        status: "failed",
        completed_at: new Date().toISOString(),
        error_message: error instanceof Error ? error.message : "Unknown import error",
      })
      .eq("id", importId);
    throw error;
  }
}

async function normalizeInboundRow(row: Record<string, unknown>, curatorId: string | null, fileName: string) {
  const requestId = requireString(row.request_id);
  const problemStatement = requireString(row.problem_statement);
  const curationNotes = buildNeedNotes(requireString(row.curation_call_details), requireString(row.solutions_shared));
  const curatedNeed = asStringArray(row.curated_need);
  const geocode = await geocodeNeedLocation({
    organization_name: requireString(row.organization_name),
    district: requireString(row.district),
    state: requireString(row.state),
  });
  return {
    id: requestId,
    organization_name: requireString(row.organization_name),
    website: requireString(row.website),
    contact_person: requireString(row.contact_person),
    designation: requireString(row.designation),
    seeker_phone: requireString(row.seeker_phone),
    seeker_email: requireString(row.seeker_email).toLowerCase(),
    requested_on: requireString(row.requested_on) || new Date().toISOString(),
    problem_statement: problemStatement,
    state: requireString(row.state),
    district: requireString(row.district),
    status: requireString(row.status) || "New",
    internal_status: requireString(row.internal_status) || "Need solution providers",
    curator_id: curatorId,
    curation_call_date: requireString(row.curation_call_date) || null,
    curation_age_days: parseNumber(row.curation_age_days, 0),
    curation_notes: curationNotes || null,
    curated_need: curatedNeed,
    demand_broadcast_needed: parseBoolean(row.demand_broadcast_needed) ?? false,
    solutions_shared_count: parseNumber(row.solutions_shared_count, 0),
    invited_providers_count: parseNumber(row.invited_providers_count, 0),
    next_action: requireString(row.status).toLowerCase() === "closed" ? "Closed" : "Follow up with seeker",
    funding_mechanism: requireString(row.funding_mechanism) || null,
    seeker_provider_agreement: requireString(row.seeker_provider_agreement) || null,
    solution_deployment_status: requireString(row.solution_deployment_status) || null,
    closure_date: requireString(row.closure_date) || null,
    feedback_about_seeker: requireString(row.feedback_about_seeker) || null,
    feedback_about_provider: requireString(row.feedback_about_provider) || null,
    approval_status: "approved",
    imported_from_batch: fileName,
    source_kind: "website_inbound_snapshot",
    last_status_change_at: new Date().toISOString(),
    last_synced_at: new Date().toISOString(),
    latitude: geocode.latitude,
    longitude: geocode.longitude,
    geocoded_label: geocode.geocoded_label || null,
    geocode_status: geocode.geocode_status,
    geocoded_at: new Date().toISOString(),
  };
}

async function importInboundWorkbook(rowsInput: unknown, fileName: string, actorEmail: string, provider: string) {
  const rows = Array.isArray(rowsInput) ? rowsInput as Record<string, unknown>[] : [];
  if (!rows.length) throw new Error("No inbound rows were received.");

  const ids = rows.map((row) => requireString(row.request_id)).filter(Boolean);
  const { data: existingRows, error: existingError } = await adminClient
    .from("gre_mis_needs")
    .select("id, source_row_signature, curator_id, organization_name, contact_person, seeker_email, curation_notes, solutions_shared_count")
    .in("id", ids);
  if (existingError) throw new Error(existingError.message);

  const existingMap = new Map((existingRows || []).map((row) => [String(row.id), row]));
  const toInsert: Record<string, unknown>[] = [];
  const toUpdate: Record<string, unknown>[] = [];
  const changedNeedIds: string[] = [];
  const solutionDeliveryEvents: Array<{
    needId: string;
    seekerName: string;
    recipientEmail: string;
    linkCount: number;
    links: string[];
  }> = [];

  for (const row of rows) {
    const requestId = requireString(row.request_id);
    if (!requestId) continue;
    const sourceRowSignature = stableInboundRowSignature(row);
    const existing = existingMap.get(requestId);

    if (existing && existing.source_row_signature === sourceRowSignature) {
      continue;
    }

    const curatorId = await resolveCuratorId(requireString(row.curator_name));
    const patch = await normalizeInboundRow(row, curatorId, fileName);
    const previousSharedCount = existing ? getSharedSolutionDeliveryCount(existing) : 0;
    const nextSharedCount = getSharedSolutionDeliveryCount(patch);
    const deliveryDelta = Math.max(0, nextSharedCount - previousSharedCount);
    if (deliveryDelta > 0) {
      solutionDeliveryEvents.push({
        needId: requestId,
        seekerName: requireString(patch.contact_person) || requireString(patch.organization_name) || "Seeker",
        recipientEmail: requireString(patch.seeker_email).toLowerCase(),
        linkCount: deliveryDelta,
        links: extractHttpLinks(patch.curation_notes),
      });
    }

    if (!existing) {
      toInsert.push({
        ...patch,
        source_row_signature: sourceRowSignature,
      });
      changedNeedIds.push(requestId);
      continue;
    }

    if (existing.source_row_signature !== sourceRowSignature) {
      if (!curatorId && requireString(existing.curator_id)) {
        patch.curator_id = requireString(existing.curator_id);
      }
      toUpdate.push({
        ...patch,
        source_row_signature: sourceRowSignature,
      });
      changedNeedIds.push(requestId);
    }
  }

  if (toInsert.length) {
    const { error } = await adminClient.from("gre_mis_needs").insert(toInsert);
    if (error) throw new Error(error.message);
  }

  for (const row of toUpdate) {
    const { id, ...patch } = row;
    const { error } = await adminClient.from("gre_mis_needs").update(patch).eq("id", id);
    if (error) throw new Error(error.message);
  }

  for (const event of solutionDeliveryEvents) {
    await recordSolutionDeliveryImpact({
      action: "gre_api_solution_links_sent",
      actorEmail,
      actorName: actorEmail || "GRE inbound sync",
      actorRole: "system",
      needId: event.needId,
      seekerName: event.seekerName,
      recipientEmail: event.recipientEmail,
      itemLabel: `${event.linkCount} solution link${event.linkCount === 1 ? "" : "s"} sent to ${event.seekerName}`,
      itemId: event.needId,
      source: "gre-api",
      linkCount: event.linkCount,
      links: event.links,
      subject: `GRE API delivered ${event.linkCount} solution link${event.linkCount === 1 ? "" : "s"}`,
    });
  }

  let aiUpdatedCount = 0;
  if (changedNeedIds.length) {
    const { data: changedNeeds, error } = await adminClient
      .from("gre_mis_needs")
      .select("*")
      .in("id", changedNeedIds);
    if (error) throw new Error(error.message);

    for (const need of changedNeeds || []) {
      try {
        await enrichNeedIntelligence(need, provider);
        aiUpdatedCount += 1;
      } catch (error) {
        await adminClient
          .from("gre_mis_needs")
          .update({
            ai_engine: provider,
            ai_enriched_at: new Date().toISOString(),
            ai_enrichment_status: error instanceof Error ? `error: ${error.message}` : "error",
          })
          .eq("id", need.id);
      }
    }
  }

  await adminClient.from("gre_mis_import_runs").insert({
    file_name: fileName,
    imported_by_email: actorEmail,
    total_rows: rows.length,
    inserted_count: toInsert.length,
    updated_count: toUpdate.length,
    ai_updated_count: aiUpdatedCount,
  });

  return {
    ok: true,
    insertedCount: toInsert.length,
    updatedCount: toUpdate.length,
    aiUpdatedCount,
  };
}

async function syncGreLiveInbounds(actorEmail: string, provider: string) {
  const report = await fetchGreReportWorkbook(greInboundReportName, 1000, "request_details_report");
  const rows = parseGreInboundWorkbookRows(report.buffer);
  const summary = await importInboundWorkbook(rows, report.fileName, actorEmail, provider);
  return {
    ...summary,
    downloadedFileName: report.fileName,
  };
}

async function syncGreChatbotData(provider: string) {
  const [traderReport, solutionReport] = await Promise.all([
    fetchGreReportWorkbook(greTraderReportName, 1000, "trader_data"),
    fetchGreReportWorkbook(greSolutionReportName, 5000, "solution_data"),
  ]);
  const bundle = buildChatbotImportBundle(solutionReport.buffer, traderReport.buffer);
  const summary = await applyChatbotImportBundle(bundle, {
    solutionFileName: solutionReport.fileName,
    traderFileName: traderReport.fileName,
  }, provider, true);
  return {
    ok: true,
    summary,
    files: {
      trader: { fileName: traderReport.fileName },
      solution: { fileName: solutionReport.fileName },
    },
  };
}

async function syncGreChatbotDataPage(provider: string, offsetInput: unknown, limitInput: unknown, includeTradersInput: unknown) {
  const offset = Math.max(0, Number(offsetInput) || 0);
  const limit = Math.min(500, Math.max(100, Number(limitInput) || 300));
  const includeTraders = parseBoolean(includeTradersInput) !== false && offset === 0;
  const [traderReport, solutionReport] = await Promise.all([
    includeTraders
      ? fetchGreReportWorkbook(greTraderReportName, 1000, "trader_data")
      : Promise.resolve({ buffer: new ArrayBuffer(0), fileName: "trader_data_skipped.xlsx" }),
    fetchGreReportWorkbook(greSolutionReportName, limit, "solution_data", offset),
  ]);
  const bundle = buildChatbotImportBundle(solutionReport.buffer, traderReport.buffer);
  const summary = await applyChatbotImportBundle(bundle, {
    solutionFileName: solutionReport.fileName,
    traderFileName: traderReport.fileName,
  }, provider, true);
  return {
    ok: true,
    offset,
    limit,
    hasMore: bundle.stats.solutionRows > 0 && bundle.stats.solutionRows === limit,
    summary,
    files: {
      trader: { fileName: traderReport.fileName, skipped: !includeTraders },
      solution: { fileName: solutionReport.fileName },
    },
  };
}

async function uploadChatbotWorkbooks(
  solutionBase64: string,
  traderBase64: string,
  solutionFileName: string,
  traderFileName: string,
  provider: string,
) {
  if (!solutionBase64 && !traderBase64) {
    throw new Error("No solution or trader workbook data was received.");
  }
  const solutionBuffer = solutionBase64 ? decodeBase64ToArrayBuffer(solutionBase64) : new ArrayBuffer(0);
  const traderBuffer = traderBase64 ? decodeBase64ToArrayBuffer(traderBase64) : new ArrayBuffer(0);
  if (!solutionBuffer.byteLength && !traderBuffer.byteLength) {
    throw new Error("Could not decode workbook data.");
  }
  const bundle = buildChatbotImportBundle(solutionBuffer, traderBuffer);
  const summary = await applyChatbotImportBundle(bundle, {
    solutionFileName: solutionFileName || "uploaded_solutions.xlsx",
    traderFileName: traderFileName || "uploaded_traders.xlsx",
  }, provider, true);
  return { ok: true, summary };
}

async function uploadChatbotNormalized(
  traders: Record<string, unknown>[],
  solutions: Record<string, unknown>[],
  offerings: Record<string, unknown>[],
  solutionFileName: string,
  traderFileName: string,
  provider: string,
) {
  const bundle: ImportBundle = {
    traders,
    solutions,
    offerings: offerings.map((row) => {
      const rp = row.raw_payload as Record<string, unknown> | undefined;
      return {
        ...row,
        search_document: rp ? buildSearchDocument([
          normalizeCell(rp.SolutionName),
          normalizeCell(rp.OfferingName),
          normalizeCell(rp.OfferingCategory),
          normalizeCell(rp.OfferingGroup),
          normalizeCell(rp.OfferingType),
          normalizeCell(rp["6M"]),
          normalizeCell(rp.PrimaryValuechain),
          normalizeCell(rp.PrimaryApplication),
          splitLooseList(normalizeCell(rp.Valuechains)),
          splitLooseList(normalizeCell(rp.Applications)),
          splitLooseList(normalizeCell(rp.Tags)),
          splitLooseList(normalizeCell(rp.Languages)),
          splitGeographies(normalizeCell(rp.Geographies)),
          stripHtml(normalizeCell(rp.AboutSolution)),
          stripHtml(normalizeCell(rp.AboutOffering)),
          normalizeCell(rp.TraderOrganisation),
        ]) : null,
      };
    }),
    stats: { solutionRows: solutions.length, traderRows: traders.length },
  };
  const summary = await applyChatbotImportBundle(bundle, {
    solutionFileName: solutionFileName || "normalized_solutions.json",
    traderFileName: traderFileName || "normalized_traders.json",
  }, provider, true);
  return { ok: true, summary };
}

function decodeBase64ToArrayBuffer(base64: string): ArrayBuffer {
  const binary = atob(base64);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i += 1) {
    bytes[i] = binary.charCodeAt(i);
  }
  return bytes.buffer;
}

async function downloadGreInboundReport() {
  const report = await fetchGreReportWorkbook(greInboundReportName, 1000, "request_details_report");
  return {
    ok: true,
    download: await createWorkbookDownloadPayload(report.buffer, report.fileName),
  };
}

async function downloadGreChatbotReport(reportKind: string) {
  const normalized = requireString(reportKind).toLowerCase();
  if (normalized === "trader") {
    const report = await fetchGreReportWorkbook(greTraderReportName, 1000, "trader_data");
    return {
      ok: true,
      kind: "trader",
      download: await createWorkbookDownloadPayload(report.buffer, report.fileName),
    };
  }
  if (normalized === "solution") {
    const report = await fetchGreReportWorkbook(greSolutionReportName, 5000, "solution_data");
    return {
      ok: true,
      kind: "solution",
      download: await createWorkbookDownloadPayload(report.buffer, report.fileName),
    };
  }
  throw new Error("Unsupported GRE chatbot report kind.");
}

function formatDdmmyy(date = new Date()) {
  const day = String(date.getDate()).padStart(2, "0");
  const month = String(date.getMonth() + 1).padStart(2, "0");
  const year = String(date.getFullYear()).slice(-2);
  return `${day}${month}${year}`;
}

function safeFilePart(value: unknown) {
  return (requireString(value) || "Seeker")
    .replace(/[\\/:*?"<>|]+/g, " ")
    .replace(/\s+/g, " ")
    .trim()
    .slice(0, 80) || "Seeker";
}


async function downloadSeekerRequestTracker(seekerKey: string, includeClosed = false) {
  const key = requireString(seekerKey);
  if (!key) throw new Error("Select a solution seeker first.");
  const isOrgKey = key.startsWith("org:");
  let query = adminClient
    .from("gre_mis_needs")
    .select("id, organization_name, contact_person, seeker_email, problem_statement, curation_notes, status, internal_status, next_action, requested_on, seeker_provider_agreement, curator_id, gre_mis_curators:curator_id(email, display_name)")
    .eq("approval_status", "approved")
    .order("requested_on", { ascending: true });
  if (!includeClosed) {
    query = query.neq("status", "Closed");
  }
  const { data, error } = isOrgKey
    ? await query.eq("organization_name", key.slice(4))
    : await query.eq("seeker_email", key.toLowerCase());
  if (error) throw new Error(error.message);
  const needs = data || [];
  if (!needs.length) throw new Error("No needs were found for this seeker.");

  const seekerLabel =
    requireString(needs[0]?.organization_name) ||
    requireString(needs[0]?.contact_person) ||
    requireString(needs[0]?.seeker_email) ||
    "Solution Seeker";
  const totalNeeds = needs.length;
  const solutionProviderNeeded = needs.filter((need) => requireString(need.internal_status).toLowerCase() === "need solution providers").length;
  const seekerResponsePending = needs.filter((need) => {
    const iStatus = requireString(need.internal_status).toLowerCase();
    const nAction = requireString(need.next_action).toLowerCase();
    return iStatus.includes("connection made") && (!nAction || nAction === "follow up with seeker");
  }).length;
  const solutionsImplemented = needs.filter((need) =>
    requireString(need.status).toLowerCase() === "closed" ||
    requireString(need.seeker_provider_agreement).toLowerCase() === "agreement completed"
  ).length;

  const html = buildStyledTrackerHtml({
    seekerLabel,
    totalNeeds,
    solutionProviderNeeded,
    seekerResponsePending,
    solutionsImplemented,
    needs,
  });
  const buffer = new TextEncoder().encode(html).buffer;
  return {
    ok: true,
    download: await createWorkbookDownloadPayload(
      buffer,
      `Solution Seeker Status - ${safeFilePart(seekerLabel)} - ${formatDdmmyy()}.xls`,
      "application/vnd.ms-excel",
    ),
  };
}

async function downloadCuratorRequestTracker(curatorId: string, includeClosed = false) {
  const id = requireString(curatorId);
  if (!id) throw new Error("Select a curator first.");
  let query = adminClient
    .from("gre_mis_needs")
    .select("id, organization_name, contact_person, seeker_email, problem_statement, curation_notes, status, internal_status, next_action, requested_on, seeker_provider_agreement, curator_id, gre_mis_curators:curator_id(email, display_name)")
    .eq("approval_status", "approved")
    .eq("curator_id", id)
    .order("requested_on", { ascending: true });
  if (!includeClosed) {
    query = query.neq("status", "Closed");
  }
  const { data, error } = await query;
  if (error) throw new Error(error.message);
  const needs = data || [];
  if (!needs.length) throw new Error("No needs were found for this curator.");
  const curator = needs[0]?.gre_mis_curators && typeof needs[0]?.gre_mis_curators === "object"
    ? needs[0]?.gre_mis_curators as Record<string, unknown>
    : {};
  const curatorLabel =
    requireString(curator.display_name) ||
    requireString(curator.email) ||
    "Curator";
  const totalNeeds = needs.length;
  const solutionProviderNeeded = needs.filter((need) => requireString(need.internal_status).toLowerCase() === "need solution providers").length;
  const seekerResponsePending = needs.filter((need) => {
    const iStatus = requireString(need.internal_status).toLowerCase();
    const nAction = requireString(need.next_action).toLowerCase();
    return iStatus.includes("connection made") && (!nAction || nAction === "follow up with seeker");
  }).length;
  const solutionsImplemented = needs.filter((need) =>
    requireString(need.status).toLowerCase() === "closed" ||
    requireString(need.seeker_provider_agreement).toLowerCase() === "agreement completed"
  ).length;

  const html = buildStyledTrackerHtml({
    seekerLabel: curatorLabel,
    titleLabel: "Curator Tracker Sheet",
    identityColumnLabel: "Seeker",
    totalNeeds,
    solutionProviderNeeded,
    seekerResponsePending,
    solutionsImplemented,
    needs,
  });
  const buffer = new TextEncoder().encode(html).buffer;
  return {
    ok: true,
    download: await createWorkbookDownloadPayload(
      buffer,
      `Curator Request Status - ${safeFilePart(curatorLabel)} - ${formatDdmmyy()}.xls`,
      "application/vnd.ms-excel",
    ),
  };
}

async function refreshNeedIntelligence(actorEmail: string, provider: string) {
  const { data: needs, error } = await adminClient
    .from("gre_mis_needs")
    .select("*")
    .eq("approval_status", "approved")
    .order("updated_at", { ascending: false })
    .limit(200);

  if (error) throw new Error(error.message);

  const staleNeeds = (needs || [])
    .filter((need) =>
      !need.ai_enriched_at ||
      !need.ai_validation_status ||
      need.ai_validation_status === "flagged" ||
      new Date(need.updated_at).getTime() >= new Date(need.ai_enriched_at).getTime(),
    )
    .slice(0, 250);

  let aiUpdatedCount = 0;
  for (const need of staleNeeds) {
    try {
      if (typeof need.latitude !== "number" || typeof need.longitude !== "number") {
        try {
          const geocode = await geocodeNeedLocation({
            organization_name: requireString(need.organization_name),
            district: requireString(need.district),
            state: requireString(need.state),
          });
          await adminClient
            .from("gre_mis_needs")
            .update({
              latitude: geocode.latitude,
              longitude: geocode.longitude,
              geocoded_label: geocode.geocoded_label || null,
              geocode_status: geocode.geocode_status,
              geocoded_at: new Date().toISOString(),
            })
            .eq("id", need.id);
        } catch {
          await adminClient
            .from("gre_mis_needs")
            .update({
              geocode_status: "geocode_failed",
              geocoded_at: new Date().toISOString(),
            })
            .eq("id", need.id);
        }
      }
      await enrichNeedIntelligence(need, provider);
      aiUpdatedCount += 1;
    } catch (error) {
      const rules = classifyNeedByRules(need);
      await adminClient
        .from("gre_mis_needs")
        .update({
          rule_thematic_hints: rules.thematicHints,
          rule_service_hints: rules.serviceHints,
          rule_keywords: rules.keywords,
          rule_6m_signals: rules.sixMSignals,
          rule_need_kind: rules.needKind,
          ai_thematic_area: rules.thematicHints[0] || null,
          ai_need_kind: rules.needKind || null,
          ai_service_kind: rules.serviceHints[0] || null,
          ai_keywords: rules.keywords,
          ai_6m_signals: rules.sixMSignals,
          ai_summary: requireString(need.problem_statement).slice(0, 500),
          ai_engine: "rules_only",
          ai_enriched_at: new Date().toISOString(),
          ai_enrichment_status: "rules_only",
          ai_validation_status: rules.thematicHints.length || rules.keywords.length ? "ready" : "flagged",
          ai_validation_flags: rules.thematicHints.length || rules.keywords.length ? [] : ["needs_review"],
          ai_confidence: rules.thematicHints.length ? 74 : rules.keywords.length ? 61 : 28,
          ai_payload: {
            mode: "rules_only",
            reason: error instanceof Error ? error.message : "Rule fallback applied.",
          },
        })
        .eq("id", need.id);
      aiUpdatedCount += 1;
    }
  }

  return {
    ok: true,
    aiUpdatedCount,
    message: `AI need intelligence refreshed for ${aiUpdatedCount} needs.`,
  };
}

async function refreshChatbotIntelligence(provider: string) {
  const { data: existing, error } = await adminClient
    .from("offerings")
    .select("offering_id, solution_id, trader_id, ai_enriched_at")
    .filter("ai_enriched_at", "is", null)
    .limit(250);

  if (error) throw new Error(error.message);
  const toEnrich = existing || [];
  if (!toEnrich.length) return { ok: true, aiUpdatedCount: 0, message: "All offerings already have AI enrichment." };

  const solutionIds = uniqueStrings(toEnrich.map((r) => requireString(r.solution_id)));
  const traderIds = uniqueStrings(toEnrich.map((r) => requireString(r.trader_id)));
  const [{ data: solutionRows }, { data: traderRows }] = await Promise.all([
    solutionIds.length ? adminClient.from("solutions").select("*").in("solution_id", solutionIds) : Promise.resolve({ data: [] }),
    traderIds.length ? adminClient.from("traders").select("*").in("trader_id", traderIds) : Promise.resolve({ data: [] }),
  ]);
  const solutionMap = new Map((solutionRows || []).map((r) => [requireString(r.solution_id), r]));
  const traderMap = new Map((traderRows || []).map((r) => [requireString(r.trader_id), r]));

  let count = 0;
  for (const offeringRow of toEnrich) {
    try {
      const fullRow = offeringRow as Record<string, unknown>;
      await enrichOfferingIntelligence(
        fullRow,
        solutionMap.get(requireString(fullRow.solution_id)) || null,
        traderMap.get(requireString(fullRow.trader_id)) || null,
        provider,
      );
      count += 1;
    } catch {
      // skip individual failures
    }
  }
  return { ok: true, aiUpdatedCount: count, message: `AI chatbot intelligence refreshed for ${count} offerings.` };
}

async function assignCurator(needId: string, curatorId: string | null, actorEmail: string) {
  const { data: needRow, error: needFetchError } = await adminClient
    .from("gre_mis_needs")
    .select("id, source_kind")
    .eq("id", needId)
    .single();
  if (needFetchError || !needRow) throw new Error(needFetchError?.message || "Need not found.");

  const sourceKind = requireString(needRow.source_kind);
  const isLocalOnlyNeed = sourceKind === "shared_form_submission" || requireString(needRow.id).startsWith("FORM-");
  let resolvedCuratorId: string | null = null;

  if (curatorId) {
    const normalizedSelection = requireString(curatorId);
    if (normalizedSelection.startsWith("curator:")) {
      resolvedCuratorId = normalizedSelection.slice("curator:".length);
    } else if (normalizedSelection.startsWith("user:")) {
      const userId = normalizedSelection.slice("user:".length);
      const { data: userRow, error: userError } = await adminClient
        .from("gre_mis_users")
        .select("id, username, first_name, full_name, email, phone, role, gre_user_id, gre_sync_status, is_active")
        .eq("id", userId)
        .single();
      if (userError || !userRow) throw new Error(userError?.message || "Selected user could not be found.");
      if (userRow.is_active === false) throw new Error("Only active users can be assigned.");

      const userRole = requireString(userRow.role).toLowerCase();
      if (!["admin", "moderator", "curator"].includes(userRole)) {
        throw new Error("Only admin, moderator, or curator users can be assigned.");
      }
      if (!isLocalOnlyNeed) {
        if (!["admin", "moderator", "curator"].includes(userRole)) {
          throw new Error("GRE-synced needs can be assigned only to GRE-registered admins, moderators, or curators.");
        }
        if (!requireString(userRow.gre_user_id)) {
          throw new Error("This user is not registered on the GRE website, so the assignment cannot sync back.");
        }
      }

      const email = requireString(userRow.email).toLowerCase();
      const { data: existingCurator, error: curatorFetchError } = await adminClient
        .from("gre_mis_curators")
        .select("id")
        .or(`user_id.eq.${userId},email.eq.${email}`)
        .order("created_at", { ascending: true })
        .limit(1)
        .maybeSingle();
      if (curatorFetchError) throw new Error(curatorFetchError.message);

      if (existingCurator?.id) {
        const { error: updateCuratorError } = await adminClient
          .from("gre_mis_curators")
          .update({
            user_id: userId,
            display_name: requireString(userRow.full_name) || requireString(userRow.first_name) || requireString(userRow.username),
            first_name: requireString(userRow.first_name) || requireString(userRow.full_name).split(" ")[0] || requireString(userRow.username),
            email,
            phone: requireString(userRow.phone) || null,
            is_active: true,
            gre_sync_status: isLocalOnlyNeed ? "local_only" : requireString(userRow.gre_sync_status) || "synced",
            gre_sync_message: isLocalOnlyNeed
              ? "Local GramEEE curator assignment enabled for shared-form needs."
              : "GRE-linked curator assignment ready.",
            gre_synced_at: new Date().toISOString(),
            updated_at: new Date().toISOString(),
          })
          .eq("id", existingCurator.id);
        if (updateCuratorError) throw new Error(updateCuratorError.message);
        resolvedCuratorId = existingCurator.id;
      } else {
        const { data: upsertedCurator, error: upsertCuratorError } = await adminClient
          .from("gre_mis_curators")
          .upsert({
            user_id: userId,
            display_name: requireString(userRow.full_name) || requireString(userRow.first_name) || requireString(userRow.username),
            first_name: requireString(userRow.first_name) || requireString(userRow.full_name).split(" ")[0] || requireString(userRow.username),
            email,
            phone: requireString(userRow.phone) || null,
            is_active: true,
            gre_sync_status: isLocalOnlyNeed ? "local_only" : requireString(userRow.gre_sync_status) || "synced",
            gre_sync_message: isLocalOnlyNeed
              ? "Local GramEEE curator assignment enabled for shared-form needs."
              : "GRE-linked curator assignment ready.",
            gre_synced_at: new Date().toISOString(),
            updated_at: new Date().toISOString(),
          }, { onConflict: "email" })
          .select("id")
          .single();
        if (upsertCuratorError || !upsertedCurator) throw new Error(upsertCuratorError?.message || "Could not create the local curator record.");
        resolvedCuratorId = requireString(upsertedCurator.id);
      }
    } else {
      resolvedCuratorId = normalizedSelection;
    }
  }

  const { error } = await adminClient
    .from("gre_mis_needs")
    .update({
      curator_id: resolvedCuratorId,
      status: "Accepted",
      updated_at: new Date().toISOString(),
    })
    .eq("id", needId);
  if (error) throw new Error(error.message);

  await adminClient.from("gre_mis_need_updates").insert({
    need_id: needId,
    update_type: "curator_assignment",
    note: resolvedCuratorId ? `Curator assigned by ${actorEmail}.` : `Curator unassigned by ${actorEmail}.`,
    created_by_email: actorEmail,
  });

  if (/^\d+$/.test(requireString(needRow.id)) && sourceKind !== "shared_form_submission") {
    const { sessionId, data: greRequest } = await fetchGreJson(`/commons-request-management-service/api/v1/request?id=${encodeURIComponent(needId)}`);
    const payload = structuredClone(greRequest);
    const curationList = Array.isArray(payload.curationList) ? payload.curationList : [];
    const primaryCuration = curationList[0] || { requestId: Number(needId) };
    if (resolvedCuratorId) {
      const { data: curatorRow } = await adminClient
        .from("gre_mis_curators")
        .select("display_name, user_id")
        .eq("id", resolvedCuratorId)
        .maybeSingle();
      let greCuratorUserId: number | null = null;
      let greCuratorName = curatorRow?.display_name || primaryCuration.curatorUserName || null;
      const mappedUserId = requireString(curatorRow?.user_id);
      if (mappedUserId) {
        const { data: mappedUser } = await adminClient
          .from("gre_mis_users")
          .select("full_name, first_name, gre_user_id")
          .eq("id", mappedUserId)
          .maybeSingle();
        greCuratorUserId = parseNumber(mappedUser?.gre_user_id, 0) || null;
        greCuratorName =
          requireString(mappedUser?.full_name) ||
          requireString(mappedUser?.first_name) ||
          greCuratorName;
      }
      primaryCuration.curatorUserId = greCuratorUserId;
      primaryCuration.curatorUserName = greCuratorName || null;
    } else {
      primaryCuration.curatorUserName = null;
      primaryCuration.curatorUserId = null;
    }
    payload.curationList = [primaryCuration, ...curationList.slice(1)];
    try {
      await updateGreRequestJson("/commons-request-management-service/api/v1/request", payload, sessionId);
      const { data: verifiedRequest } = await fetchGreJson(
        `/commons-request-management-service/api/v1/request?id=${encodeURIComponent(needId)}`,
        sessionId,
      );
      const verifiedPayload = (verifiedRequest && typeof verifiedRequest === "object") ? verifiedRequest as Record<string, unknown> : {};
      const verifiedCurationList = Array.isArray(verifiedPayload.curationList) ? verifiedPayload.curationList : [];
      const verifiedPrimaryCuration = (verifiedCurationList[0] && typeof verifiedCurationList[0] === "object")
        ? verifiedCurationList[0] as Record<string, unknown>
        : {};
      const expectedCuratorId = parseNumber(primaryCuration.curatorUserId, 0) || null;
      const actualCuratorId = parseNumber(verifiedPrimaryCuration.curatorUserId, 0) || null;
      const expectedCuratorName = requireString(primaryCuration.curatorUserName);
      const actualCuratorName = requireString(verifiedPrimaryCuration.curatorUserName);
      if (curatorId && ((expectedCuratorId && actualCuratorId !== expectedCuratorId) || (expectedCuratorName && actualCuratorName !== expectedCuratorName))) {
        throw new Error(
          `GRE curator verification failed. Expected ${expectedCuratorName || expectedCuratorId || "assigned curator"}, found ${actualCuratorName || actualCuratorId || "blank"}.`,
        );
      }
    } catch (syncError) {
      await adminClient.from("gre_mis_need_updates").insert({
        need_id: needId,
        update_type: "curator_assignment_sync_warning",
        note: `Curator assignment saved in MIS, but GRE sync needs review: ${syncError instanceof Error ? syncError.message : "unknown error"}`,
        created_by_email: actorEmail,
      });
    }
  }

  return { ok: true };
}

async function approveNeed(needId: string, decision: string, reviewNotes: string, actorEmail: string) {
  const normalizedDecision = decision === "reject" ? "rejected" : "approved";
  const { error } = await adminClient
    .from("gre_mis_needs")
    .update({
      approval_status: normalizedDecision,
      updated_at: new Date().toISOString(),
    })
    .eq("id", needId);
  if (error) throw new Error(error.message);

  await adminClient.from("gre_mis_need_updates").insert({
    need_id: needId,
    update_type: normalizedDecision === "approved" ? "admin_approved" : "admin_rejected",
    note: reviewNotes || `Need ${normalizedDecision} by admin.`,
    created_by_email: actorEmail,
  });

  return { ok: true };
}

async function submitUpdateRequest(payload: Record<string, unknown>) {
  const needId = requireString(payload.needId);
  const curatorEmail = requireString(payload.curatorEmail).toLowerCase();
  const curatorName = requireString(payload.curatorName);
  if (!needId || !curatorEmail) throw new Error("Need and curator identity are required.");

  const { data: need, error: needError } = await adminClient
    .from("gre_mis_needs")
    .select("id, approval_status, curator_id, gre_mis_curators:curator_id(email, display_name)")
    .eq("id", needId)
    .single();

  if (needError || !need) throw new Error(needError?.message || "Need not found.");
  if (need.approval_status !== "approved") throw new Error("Only approved needs can receive curator updates.");

  const assignedEmail = Array.isArray(need.gre_mis_curators)
    ? String(need.gre_mis_curators[0]?.email || "").toLowerCase()
    : String((need.gre_mis_curators as { email?: string } | null)?.email || "").toLowerCase();

  if (!assignedEmail || assignedEmail !== curatorEmail) {
    throw new Error("Only the assigned curator can submit a status update for this need.");
  }

  const row = {
    need_id: needId,
    submitted_by_curator_name: curatorName || assignedEmail,
    submitted_by_curator_email: curatorEmail,
    proposed_status: requireString(payload.proposedStatus) || null,
    proposed_internal_status: requireString(payload.proposedInternalStatus) || null,
    proposed_next_action: requireString(payload.proposedNextAction) || null,
    proposed_curation_notes: requireString(payload.proposedCurationNotes) || null,
    proposed_curation_call_date: requireString(payload.proposedCurationCallDate) || null,
    proposed_curated_need: asStringArray(payload.proposedCuratedNeed),
    proposed_funding_mechanism: requireString(payload.proposedFundingMechanism) || null,
    proposed_seeker_provider_agreement: requireString(payload.proposedSeekerProviderAgreement) || null,
    proposed_solution_deployment_status: requireString(payload.proposedSolutionDeploymentStatus) || null,
    proposed_closure_date: requireString(payload.proposedClosureDate) || null,
    proposed_feedback_about_seeker: requireString(payload.proposedFeedbackAboutSeeker) || null,
    proposed_feedback_about_provider: requireString(payload.proposedFeedbackAboutProvider) || null,
    proposed_demand_broadcast_needed:
      typeof payload.proposedDemandBroadcastNeeded === "boolean" ? payload.proposedDemandBroadcastNeeded : null,
    proposed_solutions_shared_count:
      typeof payload.proposedSolutionsSharedCount === "number" ? payload.proposedSolutionsSharedCount : null,
    proposed_invited_providers_count:
      typeof payload.proposedInvitedProvidersCount === "number" ? payload.proposedInvitedProvidersCount : null,
    approval_status: "pending",
  };

  const { error } = await adminClient.from("gre_mis_update_requests").insert(row);
  if (error) throw new Error(error.message);
  return { ok: true };
}

function normalizeBooleanInput(value: unknown) {
  if (typeof value === "boolean") return value;
  const normalized = requireString(value).toLowerCase();
  if (!normalized) return null;
  if (["true", "yes", "1"].includes(normalized)) return true;
  if (["false", "no", "0"].includes(normalized)) return false;
  return null;
}

async function applyApprovedNeedPatch(requestRow: Record<string, unknown>, actorEmail: string) {
  const greSyncResult = await syncApprovedUpdateToGre(requestRow);

  const nextNeedPatch: Record<string, unknown> = {
    updated_at: new Date().toISOString(),
  };
  const changeParts: string[] = [];

  if (requestRow.proposed_status) {
    nextNeedPatch.status = requestRow.proposed_status;
    nextNeedPatch.last_status_change_at = new Date().toISOString();
    changeParts.push(`Status -> ${requestRow.proposed_status}`);
  }
  if (requestRow.proposed_internal_status) {
    nextNeedPatch.internal_status = requestRow.proposed_internal_status;
    nextNeedPatch.last_status_change_at = new Date().toISOString();
    changeParts.push(`Internal status -> ${requestRow.proposed_internal_status}`);
  }
  if (requestRow.proposed_next_action) {
    nextNeedPatch.next_action = requestRow.proposed_next_action;
    changeParts.push(`Next action -> ${requestRow.proposed_next_action}`);
  }
  if (requestRow.proposed_curation_notes) nextNeedPatch.curation_notes = requestRow.proposed_curation_notes;
  if (requestRow.proposed_curation_call_date) nextNeedPatch.curation_call_date = requestRow.proposed_curation_call_date;
  if (Array.isArray(requestRow.proposed_curated_need)) {
    nextNeedPatch.curated_need = asStringArray(requestRow.proposed_curated_need);
    const curatedLabel = asStringArray(requestRow.proposed_curated_need).length
      ? asStringArray(requestRow.proposed_curated_need).join(", ")
      : "(cleared)";
    changeParts.push(`Curated need -> ${curatedLabel}`);
  }
  if (requestRow.proposed_funding_mechanism) {
    nextNeedPatch.funding_mechanism = requestRow.proposed_funding_mechanism;
    changeParts.push(`Funding mechanism -> ${requestRow.proposed_funding_mechanism}`);
  }
  if (requestRow.proposed_seeker_provider_agreement) {
    nextNeedPatch.seeker_provider_agreement = requestRow.proposed_seeker_provider_agreement;
    changeParts.push(`Seeker/provider agreement -> ${requestRow.proposed_seeker_provider_agreement}`);
  }
  if (requestRow.proposed_solution_deployment_status) {
    nextNeedPatch.solution_deployment_status = requestRow.proposed_solution_deployment_status;
    changeParts.push(`Deployment status -> ${requestRow.proposed_solution_deployment_status}`);
  }
  if (requestRow.proposed_closure_date) {
    nextNeedPatch.closure_date = requestRow.proposed_closure_date;
    changeParts.push(`Closure date -> ${requestRow.proposed_closure_date}`);
  }
  if (requestRow.proposed_feedback_about_seeker) nextNeedPatch.feedback_about_seeker = requestRow.proposed_feedback_about_seeker;
  if (requestRow.proposed_feedback_about_provider) nextNeedPatch.feedback_about_provider = requestRow.proposed_feedback_about_provider;
  if (requestRow.proposed_demand_broadcast_needed !== null && requestRow.proposed_demand_broadcast_needed !== undefined) {
    nextNeedPatch.demand_broadcast_needed = requestRow.proposed_demand_broadcast_needed;
  }
  if (Number.isInteger(requestRow.proposed_solutions_shared_count)) {
    nextNeedPatch.solutions_shared_count = requestRow.proposed_solutions_shared_count;
  }
  if (Number.isInteger(requestRow.proposed_invited_providers_count)) {
    nextNeedPatch.invited_providers_count = requestRow.proposed_invited_providers_count;
  }

  const { error: patchError } = await adminClient.from("gre_mis_needs").update(nextNeedPatch).eq("id", requestRow.need_id);
  if (patchError) throw new Error(patchError.message);

  await adminClient.from("gre_mis_need_updates").insert({
    need_id: requestRow.need_id,
    update_type: "curation_updated",
    note: [
      changeParts.join(" | ") || "Curation update saved.",
      "Synced to GRE website.",
      greSyncResult.unsupportedFields?.length ? `Not synced to GRE: ${greSyncResult.unsupportedFields.join(", ")}.` : "",
    ].filter(Boolean).join(" "),
    created_by_email: actorEmail,
  });

  return greSyncResult;
}

async function directCuratorUpdate(payload: Record<string, unknown>, userCtx: { user: Record<string, unknown> }) {
  const needId = requireString(payload.needId);
  if (!needId) throw new Error("Need ID is required.");
  const actorEmail = requireString(userCtx.user.email).toLowerCase();
  const actorRole = requireString(userCtx.user.role).toLowerCase();
  const isAdminActor = isAdminLikeMisRole(actorRole);

  const { data: need, error: needError } = await adminClient
    .from("gre_mis_needs")
    .select("id, approval_status, curator_id, source_kind, gre_mis_curators:curator_id(user_id, email)")
    .eq("id", needId)
    .single();
  if (needError || !need) throw new Error(needError?.message || "Need not found.");
  if (need.approval_status !== "approved") throw new Error("Only approved needs can be updated.");

  const curatorRow = Array.isArray(need.gre_mis_curators) ? need.gre_mis_curators[0] : need.gre_mis_curators;
  const assignedUserId = requireString(curatorRow?.user_id);
  const assignedEmail = requireString(curatorRow?.email).toLowerCase();
  if (!isAdminActor && assignedUserId !== requireString(userCtx.user.id) && assignedEmail !== actorEmail) {
    throw new Error("You can edit curation only for needs assigned to you.");
  }

  const requestRow = {
    need_id: needId,
    proposed_status: requireString(payload.proposedStatus) || null,
    proposed_internal_status: requireString(payload.proposedInternalStatus) || null,
    proposed_next_action: requireString(payload.proposedNextAction) || null,
    proposed_curation_notes: requireString(payload.proposedCurationNotes) || null,
    proposed_curation_call_date: requireString(payload.proposedCurationCallDate) || null,
    proposed_curated_need: asStringArray(payload.proposedCuratedNeed),
    proposed_funding_mechanism: requireString(payload.proposedFundingMechanism) || null,
    proposed_seeker_provider_agreement: requireString(payload.proposedSeekerProviderAgreement) || null,
    proposed_solution_deployment_status: requireString(payload.proposedSolutionDeploymentStatus) || null,
    proposed_closure_date: requireString(payload.proposedClosureDate) || null,
    proposed_feedback_about_seeker: requireString(payload.proposedFeedbackAboutSeeker) || null,
    proposed_feedback_about_provider: requireString(payload.proposedFeedbackAboutProvider) || null,
    proposed_demand_broadcast_needed: normalizeBooleanInput(payload.proposedDemandBroadcastNeeded),
    proposed_solutions_shared_count: null,
    proposed_invited_providers_count: null,
  };

  const isLocalOnlyNeed = requireString(need.source_kind) === "shared_form_submission" || requireString(need.id).startsWith("FORM-");
  if (isLocalOnlyNeed) {
    const nextNeedPatch: Record<string, unknown> = {
      updated_at: new Date().toISOString(),
    };
    const changeParts: string[] = [];

    if (requestRow.proposed_status) {
      nextNeedPatch.status = requestRow.proposed_status;
      nextNeedPatch.last_status_change_at = new Date().toISOString();
      changeParts.push(`Status -> ${requestRow.proposed_status}`);
    }
    if (requestRow.proposed_internal_status) {
      nextNeedPatch.internal_status = requestRow.proposed_internal_status;
      nextNeedPatch.last_status_change_at = new Date().toISOString();
      changeParts.push(`Internal status -> ${requestRow.proposed_internal_status}`);
    }
    if (requestRow.proposed_next_action) {
      nextNeedPatch.next_action = requestRow.proposed_next_action;
      changeParts.push(`Next action -> ${requestRow.proposed_next_action}`);
    }
    if (requestRow.proposed_curation_notes) nextNeedPatch.curation_notes = requestRow.proposed_curation_notes;
    if (requestRow.proposed_curation_call_date) nextNeedPatch.curation_call_date = requestRow.proposed_curation_call_date;
    if (Array.isArray(requestRow.proposed_curated_need)) {
      nextNeedPatch.curated_need = asStringArray(requestRow.proposed_curated_need);
      const curatedLabel = asStringArray(requestRow.proposed_curated_need).length
        ? asStringArray(requestRow.proposed_curated_need).join(", ")
        : "(cleared)";
      changeParts.push(`Curated need -> ${curatedLabel}`);
    }
    if (requestRow.proposed_funding_mechanism) {
      nextNeedPatch.funding_mechanism = requestRow.proposed_funding_mechanism;
      changeParts.push(`Funding mechanism -> ${requestRow.proposed_funding_mechanism}`);
    }
    if (requestRow.proposed_seeker_provider_agreement) {
      nextNeedPatch.seeker_provider_agreement = requestRow.proposed_seeker_provider_agreement;
      changeParts.push(`Seeker/provider agreement -> ${requestRow.proposed_seeker_provider_agreement}`);
    }
    if (requestRow.proposed_solution_deployment_status) {
      nextNeedPatch.solution_deployment_status = requestRow.proposed_solution_deployment_status;
      changeParts.push(`Deployment status -> ${requestRow.proposed_solution_deployment_status}`);
    }
    if (requestRow.proposed_closure_date) {
      nextNeedPatch.closure_date = requestRow.proposed_closure_date;
      changeParts.push(`Closure date -> ${requestRow.proposed_closure_date}`);
    }
    if (requestRow.proposed_feedback_about_seeker) nextNeedPatch.feedback_about_seeker = requestRow.proposed_feedback_about_seeker;
    if (requestRow.proposed_feedback_about_provider) nextNeedPatch.feedback_about_provider = requestRow.proposed_feedback_about_provider;
    if (requestRow.proposed_demand_broadcast_needed !== null && requestRow.proposed_demand_broadcast_needed !== undefined) {
      nextNeedPatch.demand_broadcast_needed = requestRow.proposed_demand_broadcast_needed;
    }

    const { error: patchError } = await adminClient.from("gre_mis_needs").update(nextNeedPatch).eq("id", needId);
    if (patchError) throw new Error(patchError.message);

    await adminClient.from("gre_mis_need_updates").insert({
      need_id: needId,
      update_type: "curation_updated_local",
      note: [
        changeParts.join(" | ") || "Local GramEEE curation updated.",
        "This update remains on GramEEE only and was not synced back to the GRE website.",
      ].filter(Boolean).join(" "),
      created_by_email: actorEmail,
    });

    return {
      ok: true,
      message: "Local GramEEE curation update saved.",
      greSync: {
        synced: false,
        mode: "local_only",
        unsupportedFields: [],
      },
    };
  }

  const greSyncResult = await applyApprovedNeedPatch(requestRow, actorEmail);
  return {
    ok: true,
    message: "Curation update saved and synced to GRE.",
    greSync: {
      synced: true,
      unsupportedFields: greSyncResult.unsupportedFields || [],
    },
  };
}

async function debugGreNeedSync(needId: string) {
  const normalizedNeedId = requireString(needId);
  if (!normalizedNeedId) throw new Error("Need ID is required.");
  const { data: misNeed, error: misError } = await adminClient
    .from("gre_mis_needs")
    .select("id, organization_name, status, internal_status, next_action, curation_notes, curation_call_date, demand_broadcast_needed, updated_at, source_kind")
    .eq("id", normalizedNeedId)
    .maybeSingle();
  if (misError) throw new Error(misError.message);
  const { sessionId, data: greRequest } = await fetchGreJson(`/commons-request-management-service/api/v1/request?id=${encodeURIComponent(normalizedNeedId)}`);
  const payload = (greRequest && typeof greRequest === "object") ? greRequest as Record<string, unknown> : {};
  const curationList = Array.isArray(payload.curationList) ? payload.curationList : [];
  const primaryCuration = (curationList[0] && typeof curationList[0] === "object") ? curationList[0] as Record<string, unknown> : {};
  return {
    ok: true,
    needId: normalizedNeedId,
    mis: misNeed || null,
    gre: {
      id: requireString(payload.id || payload.requestId),
      status: payload.status || null,
      internalStatus: payload.internalStatus || null,
      nextAction: payload.nextAction || null,
      curationListCount: curationList.length,
      primaryCuration: {
        curatorUserId: primaryCuration.curatorUserId ?? null,
        curatorUserName: primaryCuration.curatorUserName ?? null,
        callDate: primaryCuration.callDate ?? null,
        callDetails: primaryCuration.callDetails ?? null,
        demandBroadcastNeed: primaryCuration.demandBroadcastNeed ?? null,
      },
      curationListSummary: curationList.map((entry, index) => {
        const row = (entry && typeof entry === "object") ? entry as Record<string, unknown> : {};
        return {
          index,
          id: row.id ?? row.curationId ?? null,
          curatorUserId: row.curatorUserId ?? null,
          curatorUserName: row.curatorUserName ?? null,
          callDate: row.callDate ?? null,
          hasCallDetails: Boolean(requireString(row.callDetails)),
          demandBroadcastNeed: row.demandBroadcastNeed ?? null,
          updatedAt: row.updatedAt ?? row.lastUpdatedAt ?? null,
        };
      }),
    },
    sessionActive: Boolean(sessionId),
  };
}

async function debugGreNeedSyncService(needId: string) {
  const normalizedNeedId = requireString(needId);
  if (!normalizedNeedId) throw new Error("Need ID is required.");
  const { data: misNeed, error: misError } = await adminClient
    .from("gre_mis_needs")
    .select("*")
    .eq("id", normalizedNeedId)
    .maybeSingle();
  if (misError) throw new Error(misError.message);
  const { sessionId, data: greRequest } = await fetchGreJson(`/commons-request-management-service/api/v1/request?id=${encodeURIComponent(normalizedNeedId)}`);
  const payload = (greRequest && typeof greRequest === "object") ? greRequest as Record<string, unknown> : {};
  const curationList = Array.isArray(payload.curationList) ? payload.curationList : [];
  return {
    ok: true,
    needId: normalizedNeedId,
    mis: misNeed || null,
    greRaw: payload,
    greCurationList: curationList,
    sessionActive: Boolean(sessionId),
  };
}

async function reviewUpdateRequest(requestId: string, decision: string, reviewNotes: string, actorEmail: string) {
  const { data: requestRow, error: requestError } = await adminClient
    .from("gre_mis_update_requests")
    .select("*")
    .eq("id", requestId)
    .single();
  if (requestError || !requestRow) throw new Error(requestError?.message || "Update request not found.");

  if (decision === "reject") {
    const { error } = await adminClient
      .from("gre_mis_update_requests")
      .update({
        approval_status: "rejected",
        review_notes: reviewNotes || "Rejected by admin.",
        reviewed_by_email: actorEmail,
        reviewed_at: new Date().toISOString(),
      })
      .eq("id", requestId);
    if (error) throw new Error(error.message);
    return { ok: true };
  }

  const greSyncResult = await applyApprovedNeedPatch(requestRow, actorEmail);

  const { error: reviewError } = await adminClient
    .from("gre_mis_update_requests")
    .update({
      approval_status: "approved",
      review_notes: reviewNotes || "Approved by admin.",
      reviewed_by_email: actorEmail,
      reviewed_at: new Date().toISOString(),
    })
    .eq("id", requestId);
  if (reviewError) throw new Error(reviewError.message);

  return {
    ok: true,
    greSync: {
      synced: true,
      unsupportedFields: greSyncResult.unsupportedFields || [],
    },
  };
}

async function upsertOption(optionType: string, label: string) {
  const normalizedType = requireString(optionType);
  const normalizedLabel = requireString(label);
  if (!normalizedType || !normalizedLabel) throw new Error("Option type and label are required.");

  const { data: existing } = await adminClient
    .from("gre_mis_options")
    .select("id")
    .eq("option_type", normalizedType)
    .ilike("label", normalizedLabel)
    .maybeSingle();

  if (existing?.id) {
    const { error } = await adminClient.from("gre_mis_options").update({ is_active: true }).eq("id", existing.id);
    if (error) throw new Error(error.message);
    return { ok: true, reused: true };
  }

  const { data: current } = await adminClient
    .from("gre_mis_options")
    .select("sort_order")
    .eq("option_type", normalizedType)
    .order("sort_order", { ascending: false })
    .limit(1);

  const nextSortOrder = Number(current?.[0]?.sort_order || 0) + 1;
  const { error } = await adminClient.from("gre_mis_options").insert({
    option_type: normalizedType,
    label: normalizedLabel,
    sort_order: nextSortOrder,
  });
  if (error) throw new Error(error.message);
  return { ok: true };
}

const DEFAULT_PROVIDER_INTRO_TEMPLATE = `Hello {{providerName}},

We are reaching out to you from GRE platform to connect you with {{seekerLabel}}, marked in copy of this mail. They have a need for {{problemStatement}} and your solution of {{viewLink}} may be of interest to them. We would suggest you to connect mutually and take this forward. Do reach out to us if you would like us to help facilitate the conversation.

Regards,
Team GRE`;

const DEFAULT_CURATOR_FORWARD_TEMPLATE = `Hello {{assignedCuratorName}},

For the needs of {{seekerLabel}} for {{problemStatement}}, i feel the solution {{viewLink}} by {{providerName}} may be of interest to you. Kindly review and do the needful.

Regards,
{{actorName}}`;

const DEFAULT_SOLUTION_SEEKER_TEMPLATE = `Hello {{seekerLabel}},

Greetings from Team GRE.

We have identified against your stated need of

"{{problemStatement}}",

{{providerName}} offers a solution of {{solutionName}},

Link to solution {{viewLink}}.

Do let us know if this solution is of interest to you enabling us to help coordinate a meeting.

Regards,

Team GRE`;

const DEFAULT_NEED_SEEKER_TEMPLATE = `Hello {{seekerLabel}},

I have reviewed your broadcasted need for {{thematicArea}} on the GramEEE GRE Platform. We feel we can offer you a solution for this and would like to connect with you.

Regards,
{{actorName}}
{{actorPhone}}`;
const LSH_SETTINGS_KEY = "lsh_management";
const DEFAULT_LSH_MANAGEMENT_SETTINGS = {
  contactEmails: ["subekkumar@pradan.net"],
  helpCcEmails: ["help@greenruraleconomy.in"],
  requestSupportDraft: `Hello Team LSH,

We are looking at some of our needs in the Livestock domain and would like to connect with your team. Do reach out to us.

Regards,
{{name}}
{{organisation}}`,
  emailProviderDraft: `Hello Team LSH,

We would like to know more about {{offeringName}} and request a follow-up from your team.

Regards,
{{name}}
{{organisation}}`,
};
const IMPACT_VIEW_AUDIT_LOG_KEY = "impact_view_audit_log";
const IMPACT_EMAIL_AUDIT_LOG_KEY = "impact_email_audit_log";
const MAX_IMPACT_AUDIT_ENTRIES = 2500;

function normalizeGreMailTemplateLegacyPlaceholders(template: string, kind: "provider" | "curator" | "needSeeker") {
  const normalized = requireString(template)
    .replace(/\{\{\s*solutionSeeker\s*\}\}/g, "{{seekerLabel}}")
    .replace(/\{\{\s*solutionProvider\s*\}\}/g, "{{providerName}}")
    .replace(/\{\{\s*curatorName\s*\}\}/g, "{{actorName}}")
    .replace(/\{\{\s*needTheme\s*\}\}/g, "{{thematicArea}}")
    .replace(/\{\{\s*senderName\s*\}\}/g, "{{actorName}}")
    .replace(/\{\{\s*senderPhone\s*\}\}/g, "{{actorPhone}}");
  if (kind === "curator") {
    return normalized.replace(/\{\{\s*providerLabel\s*\}\}/g, "{{providerName}}");
  }
  return normalized;
}

function renderGreMailTemplateText(template: string, replacements: Record<string, unknown>) {
  return requireString(template).replace(/\{\{\s*([a-zA-Z0-9_]+)\s*\}\}/g, (_, key) => {
    const value = replacements[key];
    return value === undefined || value === null ? "" : String(value);
  });
}

async function getGreMisSetting(key: string) {
  const { data, error } = await adminClient
    .from("gre_mis_settings")
    .select("key, value_text, value_json, updated_by_email, updated_at")
    .eq("key", key)
    .maybeSingle();
  if (error) throw new Error(error.message);
  return data as Record<string, unknown> | null;
}

async function upsertGreMisSetting(key: string, valueText: string | null, valueJson: Record<string, unknown>, updatedByEmail: string) {
  const { error } = await adminClient
    .from("gre_mis_settings")
    .upsert({
      key,
      value_text: valueText,
      value_json: valueJson,
      updated_by_email: updatedByEmail || null,
      updated_at: new Date().toISOString(),
    });
  if (error) throw new Error(error.message);
}

async function appendGreMisAuditEntry(
  key: string,
  entry: Record<string, unknown>,
  updatedByEmail: string,
) {
  const current = await getGreMisSetting(key);
  const currentValue = current?.value_json && typeof current.value_json === "object"
    ? current.value_json as Record<string, unknown>
    : {};
  const currentEntries = Array.isArray(currentValue.entries) ? currentValue.entries : [];
  const entries = [entry, ...currentEntries].slice(0, MAX_IMPACT_AUDIT_ENTRIES);
  await upsertGreMisSetting(key, null, { entries }, updatedByEmail || "system:audit");
}

async function incrementGlobalImpactCounter(
  counterKey: "solutions_discovered" | "connections_made",
  delta: number,
  auditEvent: Record<string, unknown>,
) {
  const safeDelta = Math.max(0, Math.trunc(delta));
  const anonKey = Deno.env.get("SUPABASE_ANON_KEY") ?? Deno.env.get("GRE_MIS_ANON_KEY") ?? "";
  if (!safeDelta || !supabaseUrl || !anonKey) return false;
  try {
    const response = await fetch(`${supabaseUrl}/functions/v1/grameee-admin`, {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
        apikey: anonKey,
        Authorization: `Bearer ${anonKey}`,
      },
      body: JSON.stringify({
        action: "incrementImpactCounter",
        counterKey,
        delta: safeDelta,
        auditEvent,
      }),
    });
    if (!response.ok) {
      console.warn(`Impact counter update failed: ${response.status} ${await response.text()}`);
      return false;
    }
    return true;
  } catch (error) {
    console.warn("Impact counter update failed", error);
    return false;
  }
}

async function recordSolutionDeliveryImpact({
  action,
  actorEmail,
  actorName = "",
  actorRole = "",
  needId,
  seekerName = "",
  recipientEmail = "",
  itemLabel,
  itemId = "",
  providerName = "",
  source = "gre-mis",
  linkCount,
  links = [],
  subject = "",
}: {
  action: string;
  actorEmail: string;
  actorName?: string;
  actorRole?: string;
  needId: string;
  seekerName?: string;
  recipientEmail?: string;
  itemLabel: string;
  itemId?: string;
  providerName?: string;
  source?: string;
  linkCount: number;
  links?: string[];
  subject?: string;
}) {
  const safeLinkCount = Math.max(0, Math.trunc(linkCount));
  if (!safeLinkCount) return;
  const entry = {
    id: crypto.randomUUID(),
    logged_at: new Date().toISOString(),
    kind: "api_delivery",
    surface: "gre-mis",
    action,
    counter_key: "solutions_discovered",
    actor_email: requireString(actorEmail).toLowerCase() || "system:gre-sync",
    actor_name: requireString(actorName) || "GRE sync",
    actor_role: requireString(actorRole) || "system",
    recipient_email: requireString(recipientEmail).toLowerCase(),
    subject: requireString(subject),
    item_id: requireString(itemId) || requireString(needId),
    item_label: requireString(itemLabel) || `${safeLinkCount} solution link${safeLinkCount === 1 ? "" : "s"} delivered`,
    item_source: source,
    need_id: requireString(needId),
    provider_name: requireString(providerName),
    seeker_name: requireString(seekerName),
    solution_link_count: safeLinkCount,
    solution_links: uniqueStrings(links.map((link) => requireString(link)).filter(Boolean)).slice(0, 20),
  };
  await appendGreMisAuditEntry(IMPACT_VIEW_AUDIT_LOG_KEY, entry, requireString(actorEmail) || "system:gre-sync");
  await incrementGlobalImpactCounter("solutions_discovered", safeLinkCount, entry);
}

async function recordExternalSolutionDeliveryImpact(payload: Record<string, unknown>) {
  const source = requireString(payload.source) || "external-api";
  const sourceToken = requireString(payload.sourceToken);
  const requiredToken = Deno.env.get("GRE_MIS_IMPACT_SOURCE_TOKEN") ?? "";
  if (requiredToken && sourceToken !== requiredToken) {
    throw new Error("Impact delivery source is not authorised.");
  }

  const rawLinks = asStringArray(payload.links);
  const linkCount = Math.max(
    parseNumber(payload.linkCount, 0),
    rawLinks.length,
    Array.isArray(payload.solutions) ? payload.solutions.length : 0,
  );
  if (!linkCount) {
    throw new Error("No solution links were supplied for impact logging.");
  }

  await recordSolutionDeliveryImpact({
    action: requireString(payload.deliveryAction) || requireString(payload.eventAction) || "api_solution_links_sent",
    actorEmail: requireString(payload.actorEmail) || requireString(payload.senderEmail) || "system:api",
    actorName: requireString(payload.actorName) || requireString(payload.senderName) || "API delivery",
    actorRole: requireString(payload.actorRole) || "api",
    needId: requireString(payload.needId) || requireString(payload.keyword) || crypto.randomUUID(),
    seekerName: requireString(payload.seekerName) || requireString(payload.recipientName) || "User",
    recipientEmail: requireString(payload.recipientEmail),
    itemLabel: requireString(payload.itemLabel) || `${linkCount} solution link${linkCount === 1 ? "" : "s"} sent via ${source}`,
    itemId: requireString(payload.itemId),
    providerName: requireString(payload.providerName),
    source,
    linkCount,
    links: rawLinks,
    subject: requireString(payload.subject),
  });

  return { ok: true, linkCount };
}

async function getImpactAuditLogs() {
  const [viewRow, emailRow] = await Promise.all([
    getGreMisSetting(IMPACT_VIEW_AUDIT_LOG_KEY),
    getGreMisSetting(IMPACT_EMAIL_AUDIT_LOG_KEY),
  ]);
  return {
    viewLogs: Array.isArray((viewRow?.value_json as Record<string, unknown> | null)?.entries)
      ? ((viewRow?.value_json as Record<string, unknown>).entries as unknown[])
      : [],
    emailLogs: Array.isArray((emailRow?.value_json as Record<string, unknown> | null)?.entries)
      ? ((emailRow?.value_json as Record<string, unknown>).entries as unknown[])
      : [],
  };
}

async function getGreMailTemplates() {
  const [providerRow, curatorRow, solutionSeekerRow, needSeekerRow, inboundSyncRow, lshManagementRow] = await Promise.all([
    getGreMisSetting("provider_intro_template"),
    getGreMisSetting("curator_forward_template"),
    getGreMisSetting("solution_seeker_intro_template"),
    getGreMisSetting("need_seeker_intro_template"),
    getGreMisSetting("inbound_auto_sync"),
    getGreMisSetting(LSH_SETTINGS_KEY),
  ]);
  const inboundEnabledValue = (inboundSyncRow?.value_json as Record<string, unknown> | null)?.enabled;
  const inboundEnabled = typeof inboundEnabledValue === "boolean" ? Boolean(inboundEnabledValue) : true;
  const lshValue = lshManagementRow?.value_json && typeof lshManagementRow.value_json === "object"
    ? lshManagementRow.value_json as Record<string, unknown>
    : {};
  if (!inboundEnabled) {
    await upsertGreMisSetting(
      "inbound_auto_sync",
      null,
      { enabled: true },
      "system:auto-sync-default",
    );
  }

  return {
    providerIntroTemplate: normalizeGreMailTemplateLegacyPlaceholders(
      requireString(providerRow?.value_text) || DEFAULT_PROVIDER_INTRO_TEMPLATE,
      "provider",
    ),
    curatorForwardTemplate: normalizeGreMailTemplateLegacyPlaceholders(
      requireString(curatorRow?.value_text) || DEFAULT_CURATOR_FORWARD_TEMPLATE,
      "curator",
    ),
    solutionSeekerTemplate: normalizeGreMailTemplateLegacyPlaceholders(
      requireString(solutionSeekerRow?.value_text) || DEFAULT_SOLUTION_SEEKER_TEMPLATE,
      "needSeeker",
    ),
    needSeekerTemplate: normalizeGreMailTemplateLegacyPlaceholders(
      requireString(needSeekerRow?.value_text) || DEFAULT_NEED_SEEKER_TEMPLATE,
      "needSeeker",
    ),
    inboundAutoSyncEnabled: true,
    lshContactEmails: normalizeEmailList(lshValue.contactEmails).length
      ? normalizeEmailList(lshValue.contactEmails)
      : DEFAULT_LSH_MANAGEMENT_SETTINGS.contactEmails,
    lshHelpCcEmails: normalizeEmailList(lshValue.helpCcEmails).length
      ? normalizeEmailList(lshValue.helpCcEmails)
      : DEFAULT_LSH_MANAGEMENT_SETTINGS.helpCcEmails,
    lshRequestSupportTemplate: requireString(lshValue.requestSupportDraft) || DEFAULT_LSH_MANAGEMENT_SETTINGS.requestSupportDraft,
    lshEmailProviderTemplate: requireString(lshValue.emailProviderDraft) || DEFAULT_LSH_MANAGEMENT_SETTINGS.emailProviderDraft,
  };
}

async function saveGreMailTemplates(
  actorEmail: string,
  providerIntroTemplate: string,
  curatorForwardTemplate: string,
  solutionSeekerTemplate: string,
  needSeekerTemplate: string,
  inboundAutoSyncEnabled: boolean | null,
  lshContactEmails: unknown,
  lshHelpCcEmails: unknown,
  lshRequestSupportTemplate: string,
  lshEmailProviderTemplate: string,
) {
  await upsertGreMisSetting(
    "provider_intro_template",
    normalizeGreMailTemplateLegacyPlaceholders(
      requireString(providerIntroTemplate) || DEFAULT_PROVIDER_INTRO_TEMPLATE,
      "provider",
    ),
    {},
    actorEmail,
  );
  await upsertGreMisSetting(
    "curator_forward_template",
    normalizeGreMailTemplateLegacyPlaceholders(
      requireString(curatorForwardTemplate) || DEFAULT_CURATOR_FORWARD_TEMPLATE,
      "curator",
    ),
    {},
    actorEmail,
  );
  await upsertGreMisSetting(
    "solution_seeker_intro_template",
    normalizeGreMailTemplateLegacyPlaceholders(
      requireString(solutionSeekerTemplate) || DEFAULT_SOLUTION_SEEKER_TEMPLATE,
      "needSeeker",
    ),
    {},
    actorEmail,
  );
  await upsertGreMisSetting(
    "need_seeker_intro_template",
    normalizeGreMailTemplateLegacyPlaceholders(
      requireString(needSeekerTemplate) || DEFAULT_NEED_SEEKER_TEMPLATE,
      "needSeeker",
    ),
    {},
    actorEmail,
  );
  if (typeof inboundAutoSyncEnabled === "boolean") {
    await upsertGreMisSetting(
      "inbound_auto_sync",
      null,
      { enabled: inboundAutoSyncEnabled },
      actorEmail,
    );
  }
  await upsertGreMisSetting(
    LSH_SETTINGS_KEY,
    null,
    {
      contactEmails: normalizeEmailList(lshContactEmails).length
        ? normalizeEmailList(lshContactEmails)
        : DEFAULT_LSH_MANAGEMENT_SETTINGS.contactEmails,
      helpCcEmails: normalizeEmailList(lshHelpCcEmails).length
        ? normalizeEmailList(lshHelpCcEmails)
        : DEFAULT_LSH_MANAGEMENT_SETTINGS.helpCcEmails,
      requestSupportDraft: requireString(lshRequestSupportTemplate) || DEFAULT_LSH_MANAGEMENT_SETTINGS.requestSupportDraft,
      emailProviderDraft: requireString(lshEmailProviderTemplate) || DEFAULT_LSH_MANAGEMENT_SETTINGS.emailProviderDraft,
    },
    actorEmail,
  );
  return {
    ok: true,
    ...(await getGreMailTemplates()),
  };
}

async function sendProviderIntro(
  needId: string,
  providerEmail: string,
  actor: { id: string; name: string; email: string; role: string },
  providerName = "",
  offeringId = "",
  mailDraft: Record<string, unknown> | null = null,
) {
  const { data: need, error: needError } = await adminClient
    .from("gre_mis_needs")
    .select("id, organization_name, seeker_email, contact_person, problem_statement, state, district, curated_need, curator_id, gre_mis_curators:curator_id(user_id, email, display_name)")
    .eq("id", needId)
    .single();
  if (needError || !need) throw new Error(needError?.message || "Need not found.");
  const curator = Array.isArray(need.gre_mis_curators) ? need.gre_mis_curators[0] : need.gre_mis_curators;
  const curatorEmail = requireString(curator?.email).toLowerCase();
  const curatorUserId = requireString(curator?.user_id);
  const actorRole = requireString(actor.role).toLowerCase();
  const actorEmail = requireString(actor.email).toLowerCase();
  const actorName = requireString(actor.name) || actorEmail;
  const providerLabel = requireString(providerName) || "Solution Provider";
  const seekerLabel = requireString(need.organization_name) || requireString(need.contact_person) || "the solution seeker";
  const problemStatement = requireString(need.problem_statement) || "the shared problem statement";
  const viewLink = offeringId
    ? `${greMisBaseUrl}/offering-detail.html?offering_id=${encodeURIComponent(offeringId)}`
    : greMisBaseUrl;
  const isAssignedCurator = (
    (curatorUserId && curatorUserId === requireString(actor.id)) ||
    (curatorEmail && curatorEmail === actorEmail)
  );
  const shouldForwardToAssignedCurator = actorRole === "curator" || (
    ["admin", "moderator"].includes(actorRole) &&
    Boolean(curatorEmail) &&
    !isAssignedCurator
  );

  if (shouldForwardToAssignedCurator) {
    if (!curatorEmail) throw new Error("No curator is assigned to this need yet.");
    const draftTo = requireString(mailDraft?.to || curatorEmail).toLowerCase();
    const draftCc = requireString(mailDraft?.cc || actorEmail).toLowerCase();
    const subject = requireString(mailDraft?.subject) || `GRE review suggestion for ${seekerLabel}`;
    const body = requireString(mailDraft?.body) || [
      `Hello ${curator?.display_name || "Assigned Curator"},`,
      "",
      `For the needs of ${seekerLabel} for ${problemStatement}, i feel the solution ${viewLink} by ${providerLabel} may be of interest to you. Kindly review and do the needful.`,
      "",
      "Regards,",
      actorName,
    ].join("\n");

    await sendEmail({
      to: draftTo,
      cc: draftCc,
      subject,
      body,
      mailbox: "help",
    });

    await adminClient.from("gre_mis_email_log").insert({
      need_id: need.id,
      recipient_email: draftTo,
      cc_email: draftCc,
      subject,
      body_preview: body.slice(0, 1000),
      sent_by_email: actorEmail,
    });
    await appendGreMisAuditEntry(IMPACT_EMAIL_AUDIT_LOG_KEY, {
      id: crypto.randomUUID(),
      logged_at: new Date().toISOString(),
      kind: "email",
      surface: "gre-mis",
      action: "email_to_curator",
      counter_key: "connections_made",
      sender_email: actorEmail,
      sender_name: actorName,
      sender_role: actorRole,
      recipient_email: draftTo,
      cc_email: draftCc,
      reply_to: actorEmail,
      subject,
      item_id: requireString(offeringId),
      item_label: providerLabel,
      item_source: "gre-mis",
      need_id: requireString(need.id),
      provider_name: providerLabel,
      seeker_name: seekerLabel,
    }, actorEmail);

    await adminClient.from("gre_mis_need_updates").insert({
      need_id: need.id,
      update_type: "provider_intro_curator_forwarded",
      note: `Provider suggestion for ${providerEmail} was forwarded to the assigned curator ${draftTo}.`,
      created_by_email: actorEmail,
    });

    return { ok: true, message: `Assigned curator notified from ${helpGmailSenderEmail}.` };
  }

  const subject = requireString(mailDraft?.subject) || `GRE introduction: ${seekerLabel} challenge for your consideration`;
  const body = requireString(mailDraft?.body) || [
    `Hello ${providerLabel},`,
    "",
    `We are reaching out to you from GRE platform to connect you with ${seekerLabel}, marked in copy of this mail. They have a need for ${problemStatement} and your solution of ${viewLink} may be of interest to them. We would suggest you to connect mutually and take this forward. Do reach out to us if you would like us to help facilitate the conversation.`,
    "",
    "Regards,",
    "Team GRE",
  ].join("\n");
  const ccEmail = requireString(mailDraft?.cc) || [requireString(need.seeker_email).toLowerCase(), curatorEmail].filter(Boolean).join(", ");
  const toEmail = requireString(mailDraft?.to || providerEmail).toLowerCase();

  await sendEmail({
    to: toEmail,
    cc: ccEmail,
    subject,
    body,
    mailbox: "help",
  });

  await adminClient.from("gre_mis_email_log").insert({
    need_id: need.id,
    recipient_email: toEmail,
    cc_email: ccEmail,
    subject,
    body_preview: body.slice(0, 1000),
    sent_by_email: actorEmail,
  });
  await appendGreMisAuditEntry(IMPACT_EMAIL_AUDIT_LOG_KEY, {
    id: crypto.randomUUID(),
    logged_at: new Date().toISOString(),
    kind: "email",
    surface: "gre-mis",
    action: "email_to_provider",
    counter_key: "connections_made",
    sender_email: actorEmail,
    sender_name: actorName,
    sender_role: actorRole,
    recipient_email: toEmail,
    cc_email: ccEmail,
    reply_to: actorEmail,
    subject,
    item_id: requireString(offeringId),
    item_label: providerLabel,
    item_source: "gre-mis",
    need_id: requireString(need.id),
    provider_name: providerLabel,
    seeker_name: seekerLabel,
  }, actorEmail);

  await adminClient.from("gre_mis_need_updates").insert({
    need_id: need.id,
    update_type: "provider_intro_sent",
    note: `Provider introduction sent to ${providerEmail} with seeker and assigned curator copied.`,
    created_by_email: actorEmail,
  });

  return { ok: true, message: `Provider introduction email sent from ${helpGmailSenderEmail}.` };
}

async function sendSolutionSeekerIntro(
  needId: string,
  providerEmail: string,
  actor: { id: string; name: string; email: string; role: string },
  providerName = "",
  offeringId = "",
  mailDraft: Record<string, unknown> | null = null,
) {
  const { data: need, error: needError } = await adminClient
    .from("gre_mis_needs")
    .select("id, organization_name, seeker_email, contact_person, problem_statement, curation_notes, solutions_shared_count, curator_id, gre_mis_curators:curator_id(user_id, email, display_name)")
    .eq("id", needId)
    .single();
  if (needError || !need) throw new Error(needError?.message || "Need not found.");

  const seekerEmail = requireString(need.seeker_email).toLowerCase();
  if (!seekerEmail) throw new Error("This need does not yet have a seeker email address.");

  const curator = Array.isArray(need.gre_mis_curators) ? need.gre_mis_curators[0] : need.gre_mis_curators;
  const curatorEmail = requireString(curator?.email).toLowerCase();
  const actorEmail = requireString(actor.email).toLowerCase();
  const seekerLabel = requireString(need.contact_person) || requireString(need.organization_name) || "Seeker";
  const problemStatement = requireString(need.problem_statement) || "the stated need";
  const providerLabel = requireString(providerName) || "Solution Provider";
  const solutionName = requireString(mailDraft?.solutionName) || providerLabel;
  const viewLink = offeringId
    ? `${greMisBaseUrl}/offering-detail.html?offering_id=${encodeURIComponent(offeringId)}`
    : greMisBaseUrl;
  const templates = await getGreMailTemplates();
  const subject = requireString(mailDraft?.subject) || `GRE solution identified for ${seekerLabel}`;
  const body = requireString(mailDraft?.body) || normalizeGreMailTemplateLegacyPlaceholders(
    renderGreMailTemplateText(templates.solutionSeekerTemplate || DEFAULT_SOLUTION_SEEKER_TEMPLATE, {
      seekerLabel,
      problemStatement,
      providerName: providerLabel,
      solutionName,
      viewLink,
    }),
    "needSeeker",
  );
  const ccEmail = requireString(mailDraft?.cc) || ["help@greenruraleconomy.in", curatorEmail].filter(Boolean).join(", ");
  const toEmail = requireString(mailDraft?.to || seekerEmail).toLowerCase();

  await sendEmail({
    to: toEmail,
    cc: ccEmail,
    subject,
    body,
    mailbox: "solution",
  });

  await adminClient.from("gre_mis_email_log").insert({
    need_id: need.id,
    recipient_email: toEmail,
    cc_email: ccEmail,
    subject,
    body_preview: body.slice(0, 1000),
    sent_by_email: actorEmail,
  });
  await appendGreMisAuditEntry(IMPACT_EMAIL_AUDIT_LOG_KEY, {
    id: crypto.randomUUID(),
    logged_at: new Date().toISOString(),
    kind: "email",
    surface: "gre-mis",
    action: "email_to_seeker",
    counter_key: "connections_made",
    sender_email: actorEmail,
    sender_name: actor.name,
    sender_role: actor.role,
    recipient_email: toEmail,
    cc_email: ccEmail,
    reply_to: actorEmail,
    subject,
    item_id: requireString(offeringId),
    item_label: solutionName,
    item_source: "gre-mis",
    need_id: requireString(need.id),
    provider_name: providerLabel,
    seeker_name: seekerLabel,
  }, actorEmail);
  await recordSolutionDeliveryImpact({
    action: "solution_link_sent_to_seeker",
    actorEmail,
    actorName: actor.name,
    actorRole: actor.role,
    needId: requireString(need.id),
    seekerName: seekerLabel,
    recipientEmail: toEmail,
    itemLabel: solutionName,
    itemId: requireString(offeringId),
    providerName: providerLabel,
    source: "gre-mis",
    linkCount: 1,
    links: [viewLink],
    subject,
  });

  const nextNotes = appendSharedSolutionToCurationNotes(
    requireString(need.curation_notes),
    solutionName,
    providerLabel,
    viewLink,
  );
  const previousSharedCount = getSharedSolutionDeliveryCount(need);
  const nextSharedCount = Math.max(previousSharedCount + 1, getSharedSolutionDeliveryCount({ curation_notes: nextNotes }));
  await adminClient
    .from("gre_mis_needs")
    .update({
      curation_notes: nextNotes || null,
      solutions_shared_count: nextSharedCount,
      updated_at: new Date().toISOString(),
    })
    .eq("id", need.id);

  await adminClient.from("gre_mis_need_updates").insert({
    need_id: need.id,
    update_type: "solution_shared_with_seeker",
    note: `Solution ${solutionName} by ${providerLabel} was shared with seeker ${toEmail}.`,
    created_by_email: actorEmail,
  });

  return { ok: true, message: `Seeker outreach email sent from ${solutionGmailSenderEmail}.` };
}

async function buildNeedSeekerIntroDraft(needId: string, grameeeAccessToken: string, grameeeUserSummary: unknown = null) {
  const normalizedToken = requireString(grameeeAccessToken);
  const authUser = normalizedToken
    ? await resolveGrameeeAuthUser(normalizedToken)
    : resolveGrameeeSummaryFallback(grameeeUserSummary);
  if (!authUser) {
    throw new Error("Your GramEEE login could not be verified. Please sign in again.");
  }
  if (authUser.user_metadata?.grameee_removed === true || authUser.app_metadata?.grameee_removed === true) {
    throw new Error("This GramEEE account is no longer active.");
  }

  const userMetadata = (authUser.user_metadata || authUser.raw_user_meta_data || {}) as Record<string, unknown>;
  const actorEmail = requireString(authUser.email).toLowerCase();
  if (!actorEmail) throw new Error("Your GramEEE login is missing an email address.");
  const actorName =
    requireString(userMetadata.full_name) ||
    requireString(userMetadata.first_name) ||
    requireString(userMetadata.username) ||
    actorEmail;
  const actorPhone = requireString(userMetadata.phone);

  const { data: need, error: needError } = await adminClient
    .from("gre_mis_needs")
    .select("id, organization_name, contact_person, seeker_email, state, district, problem_statement, ai_thematic_area, override_thematic_area, curator_id, gre_mis_curators:curator_id(email, display_name)")
    .eq("id", needId)
    .single();
  if (needError || !need) throw new Error(needError?.message || "Need not found.");

  const seekerEmail = requireString(need.seeker_email).toLowerCase();
  if (!seekerEmail) throw new Error("This need does not yet have a seeker email address.");

  const curator = Array.isArray(need.gre_mis_curators) ? need.gre_mis_curators[0] : need.gre_mis_curators;
  const curatorEmail = requireString(curator?.email).toLowerCase();
  const seekerLabel = requireString(need.contact_person) || requireString(need.organization_name) || "Solution Seeker";
  const thematicArea =
    requireString((need as Record<string, unknown>).override_thematic_area) ||
    requireString((need as Record<string, unknown>).ai_thematic_area) ||
    "this need";
  const templates = await getGreMailTemplates();
  const subject = `Response to your GramEEE GRE need on ${thematicArea}`;
  const body = normalizeGreMailTemplateLegacyPlaceholders(
    renderGreMailTemplateText(templates.needSeekerTemplate || DEFAULT_NEED_SEEKER_TEMPLATE, {
      seekerLabel,
      thematicArea,
      actorName,
      actorPhone,
    }),
    "needSeeker",
  );
  const ccEmail = [actorEmail, "solution@greenruraleconomy.in", curatorEmail]
    .filter(Boolean)
    .filter((value, index, list) => list.indexOf(value) === index)
    .join(", ");

  return {
    needId: requireString(need.id),
    actorEmail,
    actorName,
    seekerEmail,
    seekerLabel,
    thematicArea,
    subject,
    body,
    ccEmail,
    from: `Team GRE <${helpGmailSenderEmail}>`,
    replyTo: actorEmail,
  };
}

async function sendNeedSeekerIntro(needId: string, grameeeAccessToken: string, grameeeUserSummary: unknown = null) {
  const draft = await buildNeedSeekerIntroDraft(needId, grameeeAccessToken, grameeeUserSummary);

  await sendEmail({
    to: draft.seekerEmail,
    cc: draft.ccEmail,
    subject: draft.subject,
    body: draft.body,
    mailbox: "help",
  });

  await adminClient.from("gre_mis_email_log").insert({
    need_id: draft.needId,
    recipient_email: draft.seekerEmail,
    cc_email: draft.ccEmail,
    subject: draft.subject,
    body_preview: draft.body.slice(0, 1000),
    sent_by_email: draft.actorEmail,
  });
  await appendGreMisAuditEntry(IMPACT_EMAIL_AUDIT_LOG_KEY, {
    id: crypto.randomUUID(),
    logged_at: new Date().toISOString(),
    kind: "email",
    surface: "needs-map",
    action: "reach_out_to_seeker",
    counter_key: "connections_made",
    sender_email: draft.actorEmail,
    sender_name: draft.actorName,
    sender_role: "user",
    recipient_email: draft.seekerEmail,
    cc_email: draft.ccEmail,
    reply_to: draft.actorEmail,
    subject: draft.subject,
    item_id: "",
    item_label: draft.thematicArea,
    item_source: "needs-map",
    need_id: requireString(draft.needId),
    seeker_name: draft.seekerLabel,
  }, draft.actorEmail);

  await adminClient.from("gre_mis_need_updates").insert({
    need_id: draft.needId,
    update_type: "needs_map_seeker_intro_sent",
    note: `Needs Map outreach mail sent to seeker ${draft.seekerEmail} by ${draft.actorEmail}.`,
    created_by_email: draft.actorEmail,
  });

  return { ok: true, message: `Seeker introduction email sent from ${helpGmailSenderEmail}.` };
}

async function sendCuratorMessage(
  needId: string,
  actorName: string,
  actorEmail: string,
  message: string,
) {
  const { data: need, error } = await adminClient
    .from("gre_mis_needs")
    .select("id, organization_name, seeker_email, contact_person, problem_statement, state, district, gre_mis_curators:curator_id(email, display_name)")
    .eq("id", needId)
    .single();
  if (error || !need) throw new Error(error?.message || "Need not found.");
  const curator = Array.isArray(need.gre_mis_curators) ? need.gre_mis_curators[0] : need.gre_mis_curators;
  const curatorEmail = requireString(curator?.email).toLowerCase();
  if (!curatorEmail) throw new Error("No curator is assigned to this need yet.");

  const subject = `GRE MIS message on Need ${need.id}: ${need.organization_name}`;
  const body = [
    `Hello ${curator?.display_name || "Curator"},`,
    "",
    `${actorName || actorEmail} has sent a message from the GRE MIS dashboard regarding the need below.`,
    "",
    `Organization: ${need.organization_name}`,
    `Contact person: ${need.contact_person || "Not provided"}`,
    `Location: ${need.state || "Not provided"}${need.district ? ` / ${need.district}` : ""}`,
    "",
    "Problem statement:",
    `${need.problem_statement}`,
    "",
    "Message:",
    message || "No additional message provided.",
    "",
    `Reply to: ${actorEmail}`,
    "",
    "Regards,",
    "Green Rural Economy",
  ].join("\n");

  await sendEmail({
    to: curatorEmail,
    cc: actorEmail,
    subject,
    body,
  });

  await adminClient.from("gre_mis_email_log").insert({
    need_id: need.id,
    recipient_email: curatorEmail,
    cc_email: actorEmail,
    subject,
    body_preview: body.slice(0, 1000),
    sent_by_email: actorEmail,
  });
  await appendGreMisAuditEntry(IMPACT_EMAIL_AUDIT_LOG_KEY, {
    id: crypto.randomUUID(),
    logged_at: new Date().toISOString(),
    kind: "email",
    surface: "gre-mis",
    action: "curator_message",
    counter_key: "connections_made",
    sender_email: actorEmail,
    sender_name: actorName,
    sender_role: "curator",
    recipient_email: curatorEmail,
    cc_email: actorEmail,
    reply_to: actorEmail,
    subject,
    item_source: "gre-mis",
    need_id: requireString(need.id),
    seeker_name: requireString(need.contact_person) || requireString(need.organization_name),
  }, actorEmail);

  return { ok: true, message: `Message sent to ${curator?.display_name || "the curator"}.` };
}

// ── My Solutions helpers ──────────────────────────────────────────────

function normalizeOrgForMatch(value: unknown) {
  return requireString(value)
    .toLowerCase()
    .replace(/\s+/g, " ")
    .trim();
}

function splitServiceCostValue(value: unknown, fallbackUnit: unknown = "") {
  let text = requireString(value).replace(/\s+/g, " ").trim();
  let unit = requireString(fallbackUnit).replace(/\s+/g, " ").trim();
  const knownUnits = [
    "Can be quoted after finalising scope",
    "Per day",
    "Per hour",
    "Per person",
  ];
  const parenMatch = text.match(/^(.*?)\s*\(([^)]+)\)\s*$/);
  if (parenMatch) {
    text = requireString(parenMatch[1]);
    if (!unit) unit = requireString(parenMatch[2]);
  }
  for (const candidate of knownUnits) {
    const pattern = new RegExp(`\\s*${candidate.replace(/[.*+?^${}()|[\]\\]/g, "\\$&")}\\s*$`, "i");
    if (pattern.test(text)) {
      text = text.replace(pattern, "").trim();
      if (!unit) unit = candidate;
      break;
    }
  }
  if (unit && text.toLowerCase().endsWith(unit.toLowerCase())) {
    text = text.slice(0, -unit.length).trim();
  }
  return { value: text, unit };
}

function isPrivilegedMySolutionsUser(userCtx: { user: Record<string, unknown> }, summary: Record<string, unknown>) {
  const role = requireString(
    userCtx.user.role ||
    summary.role ||
    summary.user_role ||
    summary.access_role ||
    summary.grameee_role,
  ).toLowerCase();
  return ["admin", "moderator"].includes(role);
}

type GreMisOrgMembership = {
  role: string;
  status: string;
  organisation_id: string;
  organisation_name: string;
  normalized_name: string;
  gre_trader_id: string;
};

const ORG_ROLE_LEVELS: Record<string, number> = {
  org_viewer: 1,
  org_editor: 2,
  org_admin: 3,
};

function orgRoleMeets(role: unknown, minimumRole: "org_viewer" | "org_editor" | "org_admin") {
  return (ORG_ROLE_LEVELS[requireString(role)] || 0) >= ORG_ROLE_LEVELS[minimumRole];
}

async function getApprovedOrgMemberships(userCtx: { user: Record<string, unknown> }): Promise<GreMisOrgMembership[]> {
  const userId = requireString(userCtx.user.id);
  const userEmail = requireString(userCtx.user.email).toLowerCase();
  if (!userId && !userEmail) return [];

  const membershipMap = new Map<string, GreMisOrgMembership>();
  const collect = (rows: Array<Record<string, unknown>> | null | undefined) => {
    for (const row of rows || []) {
      const orgRow = Array.isArray(row.organisation) ? row.organisation[0] : row.organisation;
      const org = (orgRow && typeof orgRow === "object" ? orgRow : {}) as Record<string, unknown>;
      const membership: GreMisOrgMembership = {
        role: requireString(row.role),
        status: requireString(row.status),
        organisation_id: requireString(row.organisation_id),
        organisation_name: requireString(org.name),
        normalized_name: normalizeOrgForMatch(org.normalized_name || org.name),
        gre_trader_id: requireString(org.gre_trader_id),
      };
      if (membership.status === "approved" && membership.organisation_id) {
        membershipMap.set(`${membership.organisation_id}:${membership.role}`, membership);
      }
    }
  };

  if (userId) {
    const { data, error } = await adminClient
      .from("gre_mis_organisation_memberships")
      .select("role,status,organisation_id,organisation:gre_mis_organisations(id,name,normalized_name,gre_trader_id)")
      .eq("status", "approved")
      .eq("user_id", userId);
    if (error) throw new Error(error.message);
    collect(data as Array<Record<string, unknown>>);
  }
  if (userEmail) {
    const { data, error } = await adminClient
      .from("gre_mis_organisation_memberships")
      .select("role,status,organisation_id,organisation:gre_mis_organisations(id,name,normalized_name,gre_trader_id)")
      .eq("status", "approved")
      .eq("user_email", userEmail);
    if (error) throw new Error(error.message);
    collect(data as Array<Record<string, unknown>>);
  }
  return Array.from(membershipMap.values());
}

function membershipMatches(
  memberships: GreMisOrgMembership[],
  input: { organisationId?: unknown; organisationNames?: unknown[]; traderIds?: unknown[] },
  minimumRole: "org_viewer" | "org_editor" | "org_admin" = "org_viewer",
) {
  const organisationId = requireString(input.organisationId);
  const orgNames = (input.organisationNames || []).map(normalizeOrgForMatch).filter(Boolean);
  const traderIds = (input.traderIds || []).map(requireString).filter(Boolean);
  return memberships.some((membership) => {
    if (!orgRoleMeets(membership.role, minimumRole)) return false;
    if (organisationId && membership.organisation_id === organisationId) return true;
    if (membership.gre_trader_id && traderIds.includes(membership.gre_trader_id)) return true;
    if (membership.normalized_name && orgNames.includes(membership.normalized_name)) return true;
    return false;
  });
}

async function ensureGreMisOrganisation(
  organisationName: unknown,
  traderId: unknown = "",
  source: unknown = "gre_mis",
) {
  const name = requireString(organisationName);
  const normalizedName = normalizeOrgForMatch(name);
  if (!normalizedName) return "";
  const greTraderId = requireString(traderId);
  const { data: existing, error: existingError } = await adminClient
    .from("gre_mis_organisations")
    .select("id, gre_trader_id")
    .eq("normalized_name", normalizedName)
    .maybeSingle();
  if (existingError) throw new Error(existingError.message);
  if (existing) {
    if (greTraderId && !requireString(existing.gre_trader_id)) {
      await adminClient
        .from("gre_mis_organisations")
        .update({ gre_trader_id: greTraderId })
        .eq("id", existing.id);
    }
    return requireString(existing.id);
  }
  const { data, error } = await adminClient
    .from("gre_mis_organisations")
    .insert({
      name,
      normalized_name: normalizedName,
      gre_trader_id: greTraderId || null,
      source: requireString(source) || "gre_mis",
    })
    .select("id")
    .single();
  if (error) throw new Error(error.message);
  return requireString(data.id);
}

async function upsertOrganisationMembership(input: {
  organisationId: unknown;
  userId?: unknown;
  userEmail?: unknown;
  role?: unknown;
  status?: unknown;
  approvedBy?: unknown;
  notes?: unknown;
}) {
  const organisationId = requireString(input.organisationId);
  const userEmail = requireString(input.userEmail).toLowerCase();
  if (!organisationId || !userEmail) return;
  const role = requireString(input.role) || "org_viewer";
  const status = requireString(input.status) || "pending";
  const row: Record<string, unknown> = {
    organisation_id: organisationId,
    user_id: requireString(input.userId) || null,
    user_email: userEmail,
    role,
    status,
    requested_by: requireString(input.userId) || null,
    notes: requireString(input.notes) || null,
  };
  if (status === "approved") {
    row.approved_by = requireString(input.approvedBy) || null;
    row.approved_at = new Date().toISOString();
  }
  const { error } = await adminClient
    .from("gre_mis_organisation_memberships")
    .upsert(row, { onConflict: "organisation_id,user_email" });
  if (error) throw new Error(error.message);
}

async function approveSubmitterMembershipForSubmission(
  submission: Record<string, unknown>,
  payload: Record<string, unknown>,
) {
  const submitterEmail = requireString(submission.submitter_email || payload.submitter_email || payload.submitterEmail).toLowerCase();
  if (requireString(submission.source_mode) !== "signed_in" || !submitterEmail) return;
  const organisationId = requireString(submission.organisation_id) || await ensureGreMisOrganisation(
    submission.organization_name || payload.organization_name || payload.organizationName,
    submission.existing_trader_id || payload.existing_trader_id || payload.existingTraderId,
    "approved_submission",
  );
  if (!organisationId) return;
  await upsertOrganisationMembership({
    organisationId,
    userId: submission.submitter_user_id,
    userEmail: submitterEmail,
    role: "org_admin",
    status: "approved",
    notes: "Approved automatically when signed-in organisation submission was approved by GramEEE admin.",
  });
}

async function fetchOrganisationMemberships(userCtx: { user: Record<string, unknown> }) {
  assertRoles(userCtx, ["admin", "moderator"], "Admin or moderator access is required.");
  const { data, error } = await adminClient
    .from("gre_mis_organisation_memberships")
    .select("id,organisation_id,user_id,user_email,role,status,requested_at,approved_at,notes,organisation:gre_mis_organisations(id,name,normalized_name,gre_trader_id)")
    .order("requested_at", { ascending: false })
    .limit(500);
  if (error) throw new Error(error.message);
  return { ok: true, memberships: data || [] };
}

async function fetchMyOrganisationAccess(userCtx: { user: Record<string, unknown> }) {
  const memberships = await getApprovedOrgMemberships(userCtx);
  const adminMemberships = memberships.filter((membership) => membership.role === "org_admin");
  if (!adminMemberships.length) {
    return { ok: true, organisations: [], memberships: [] };
  }
  const organisationIds = uniqueStrings(adminMemberships.map((membership) => membership.organisation_id));
  const { data, error } = await adminClient
    .from("gre_mis_organisation_memberships")
    .select("id,organisation_id,user_id,user_email,role,status,requested_at,approved_at,notes,organisation:gre_mis_organisations(id,name,normalized_name,gre_trader_id)")
    .in("organisation_id", organisationIds)
    .order("requested_at", { ascending: false });
  if (error) throw new Error(error.message);
  return {
    ok: true,
    organisations: adminMemberships.map((membership) => ({
      id: membership.organisation_id,
      name: membership.organisation_name,
      gre_trader_id: membership.gre_trader_id,
      role: membership.role,
    })),
    memberships: data || [],
  };
}

async function updateMyOrganisationMember(payload: Record<string, unknown>, userCtx: { user: Record<string, unknown> }) {
  const actorMemberships = await getApprovedOrgMemberships(userCtx);
  const organisationId = requireString(payload.organisation_id || payload.organization_id);
  const membershipId = requireString(payload.membershipId || payload.id);
  const userEmail = requireString(payload.user_email || payload.email).toLowerCase();
  const userId = requireString(payload.user_id);
  const role = requireString(payload.role) || "org_viewer";
  const status = requireString(payload.status) || "pending";
  if (!organisationId) throw new Error("Organisation is required.");
  if (!userEmail && !membershipId) throw new Error("User email is required.");
  if (!["org_admin", "org_editor", "org_viewer"].includes(role)) throw new Error("Invalid organisation role.");
  if (!["pending", "approved", "rejected", "revoked"].includes(status)) throw new Error("Invalid membership status.");
  const actorCanManage = actorMemberships.some((membership) => (
    membership.organisation_id === organisationId &&
    membership.status === "approved" &&
    membership.role === "org_admin"
  ));
  if (!actorCanManage) throw new Error("Organisation admin access is required.");

  let existing: Record<string, unknown> | null = null;
  if (membershipId) {
    const { data, error } = await adminClient
      .from("gre_mis_organisation_memberships")
      .select("*")
      .eq("id", membershipId)
      .eq("organisation_id", organisationId)
      .maybeSingle();
    if (error) throw new Error(error.message);
    if (!data) throw new Error("Organisation membership not found.");
    existing = data;
  }

  const targetEmail = requireString(userEmail || existing?.user_email).toLowerCase();
  if (!targetEmail) throw new Error("User email is required.");
  if (existing && requireString(existing.role) === "org_admin" && requireString(existing.status) === "approved") {
    const downgradingAdmin = role !== "org_admin" || status !== "approved";
    if (downgradingAdmin) {
      const { count, error } = await adminClient
        .from("gre_mis_organisation_memberships")
        .select("id", { count: "exact", head: true })
        .eq("organisation_id", organisationId)
        .eq("role", "org_admin")
        .eq("status", "approved");
      if (error) throw new Error(error.message);
      if ((count || 0) <= 1) throw new Error("At least one approved organisation admin is required.");
    }
  }

  const row: Record<string, unknown> = {
    organisation_id: organisationId,
    user_email: targetEmail,
    user_id: userId || existing?.user_id || null,
    role,
    status,
    notes: requireString(payload.notes) || requireString(existing?.notes) || null,
  };
  if (["approved", "rejected", "revoked"].includes(status)) {
    row.approved_at = new Date().toISOString();
  }

  const query = adminClient.from("gre_mis_organisation_memberships");
  const { error } = membershipId
    ? await query.update(row).eq("id", membershipId).eq("organisation_id", organisationId)
    : await query.upsert(row, { onConflict: "organisation_id,user_email" });
  if (error) throw new Error(error.message);
  return { ok: true, message: "Organisation member updated." };
}

async function updateOrganisationMembership(payload: Record<string, unknown>, userCtx: { user: Record<string, unknown> }) {
  assertRoles(userCtx, ["admin", "moderator"], "Admin or moderator access is required.");
  const membershipId = requireString(payload.membershipId || payload.id);
  const organisationName = requireString(payload.organization_name || payload.organisation_name || payload.organisationName);
  const traderId = requireString(payload.gre_trader_id || payload.trader_id);
  const userEmail = requireString(payload.user_email || payload.email).toLowerCase();
  const userId = requireString(payload.user_id);
  const role = requireString(payload.role) || "org_viewer";
  const status = requireString(payload.status) || "pending";
  if (!["org_admin", "org_editor", "org_viewer"].includes(role)) throw new Error("Invalid organisation role.");
  if (!["pending", "approved", "rejected", "revoked"].includes(status)) throw new Error("Invalid membership status.");

  let organisationId = requireString(payload.organisation_id || payload.organization_id);
  if (!organisationId) {
    organisationId = await ensureGreMisOrganisation(organisationName, traderId, "admin_membership");
  }
  if (!organisationId || !userEmail) throw new Error("Organisation and user email are required.");
  const row: Record<string, unknown> = {
    organisation_id: organisationId,
    user_id: userId || null,
    user_email: userEmail,
    role,
    status,
    notes: requireString(payload.notes) || null,
  };
  if (["approved", "rejected", "revoked"].includes(status)) {
    row.approved_at = new Date().toISOString();
  }
  const query = adminClient.from("gre_mis_organisation_memberships");
  const { error } = membershipId
    ? await query.update(row).eq("id", membershipId)
    : await query.upsert(row, { onConflict: "organisation_id,user_email" });
  if (error) throw new Error(error.message);
  return { ok: true, message: "Organisation membership updated." };
}

function localOfferingToMySolutionRecord(offering: Record<string, unknown>) {
  const solutionRow = Array.isArray(offering.solution) ? offering.solution[0] : offering.solution;
  const traderRow = Array.isArray(offering.trader) ? offering.trader[0] : offering.trader;
  const rawPayload = getStoredPayloadRecord(offering.raw_payload);
  const solutionPayload = getStoredPayloadRecord((solutionRow as Record<string, unknown> | undefined)?.raw_payload);
  const originalPayload = Object.keys(rawPayload).length ? rawPayload : solutionPayload;
  const offeringId = requireString(offering.offering_id);
  const isLocalMisOffering = offeringId.startsWith("MIS-OFFERING-");
  const organizationName = requireString(traderRow?.organisation_name || traderRow?.trader_name || originalPayload.organization_name);
  const submitterName = requireString(originalPayload.submitter_name || traderRow?.poc_name);
  const submitterEmail = requireString(originalPayload.submitter_email || traderRow?.email).toLowerCase();
  const submitterPhone = requireString(originalPayload.submitter_phone || traderRow?.mobile);
  const offeringServiceCost = requireString(offering.service_cost);
  const originalServiceCost = requireString(originalPayload.service_cost);
  const serviceCostParts = splitServiceCostValue(
    offeringServiceCost || originalServiceCost,
    offeringServiceCost ? "" : originalPayload.service_cost_unit,
  );
  return {
    id: `${isLocalMisOffering ? "local" : "offering"}:${offeringId}`,
    submission_type: "solution",
    source_mode: isLocalMisOffering ? "local_mis_published" : "gre_offering",
    submitter_name: submitterName,
    submitter_email: submitterEmail,
    submitter_phone: submitterPhone,
    organization_name: organizationName,
    existing_trader_id: requireString(offering.trader_id),
    existing_trader_name: organizationName,
    org_exists_on_gre: Boolean(requireString(offering.trader_id)),
    approval_status: "approved",
    admin_review_notes: "",
    gre_sync_status: isLocalMisOffering ? "synced_local_only" : "synced_gre",
    synced_to_gre: !isLocalMisOffering,
    parent_submission_id: "",
    local_edit_version: 0,
    conflict_with_gre_sync: false,
    created_at: offering.created_at_source || offering.updated_at || null,
    updated_at: offering.updated_at || offering.created_at_source || null,
    offering_name: requireString(offering.offering_name || originalPayload.offering_name || solutionRow?.solution_name),
    offering_category: requireString(offering.offering_category || originalPayload.offering_category),
    offering_type: requireString(offering.offering_type || originalPayload.offering_type),
    about_offering_text: requireString(offering.about_offering_text || originalPayload.about_offering_text || solutionRow?.about_solution_text),
    tags: asStringArray(offering.tags || originalPayload.tags),
    geographies: asStringArray(offering.geographies || originalPayload.geographies),
    languages: normalizeLanguageArray(offering.languages || originalPayload.languages),
    location_availability: requireString(offering.location_availability || originalPayload.location_availability),
    contact_details: requireString(offering.contact_details || originalPayload.contact_details || originalPayload.product_contact_details),
    trainer_name: requireString(offering.trainer_name || originalPayload.trainer_name),
    trainer_email: requireString(offering.trainer_email || originalPayload.trainer_email),
    trainer_phone: requireString(offering.trainer_phone || originalPayload.trainer_phone),
    trainer_details_text: requireString(offering.trainer_details_text || originalPayload.trainer_details_text),
    duration: requireString(offering.duration || originalPayload.duration),
    duration_unit: requireString(originalPayload.duration_unit),
    prerequisites: requireString(offering.prerequisites || originalPayload.prerequisites),
    service_cost: serviceCostParts.value,
    service_cost_unit: serviceCostParts.unit,
    cost_remarks: requireString(offering.cost_remarks || originalPayload.cost_remarks),
    support_post_service: requireString(offering.support_post_service || originalPayload.support_post_service),
    support_post_service_cost: requireString(offering.support_post_service_cost || originalPayload.support_post_service_cost),
    delivery_mode: requireString(offering.delivery_mode || originalPayload.delivery_mode),
    certification_offered: requireString(offering.certification_offered || originalPayload.certification_offered || "Not Provided"),
    grade_capacity: requireString(offering.grade_capacity || originalPayload.grade_capacity || originalPayload.grade_or_capacity),
    product_cost: requireString(offering.product_cost || originalPayload.product_cost || originalPayload.cost),
    product_cost_quote_on_scope: requireString(originalPayload.product_cost_quote_on_scope),
    lead_time: requireString(offering.lead_time || originalPayload.lead_time),
    support_details: requireString(offering.support_details || originalPayload.support_details),
    solution_image_url: requireString(solutionRow?.solution_image_url || originalPayload.solution_image_url),
    service_brochure_url: requireString(offering.service_brochure_url || originalPayload.service_brochure_url),
    product_brochure_url: requireString(offering.product_brochure_url || originalPayload.product_brochure_url),
    knowledge_content_url: requireString(offering.knowledge_content_url || originalPayload.knowledge_content_url),
    knowledge_video_url: requireString(originalPayload.knowledge_video_url),
    knowledge_document_url: requireString(originalPayload.knowledge_document_url),
    parent_name: "",
    offering_id: offeringId,
    gre_link: requireString(offering.gre_link),
  };
}

async function fetchMySolutions(userCtx: { user: Record<string, unknown> }, grameeeUserSummary: unknown = null) {
  const userId = requireString(userCtx.user.id);
  const userEmail = requireString(userCtx.user.email).toLowerCase();
  if (!userId && !userEmail) throw new Error("User identity not found.");
  const summary = grameeeUserSummary && typeof grameeeUserSummary === "object"
    ? grameeeUserSummary as Record<string, unknown>
    : {};
  const userOrganisation = normalizeOrgForMatch(
    summary.organization ||
    summary.organisation ||
    summary.org ||
    summary.organization_name ||
    summary.organisation_name,
  );
  const isPrivilegedUser = isPrivilegedMySolutionsUser(userCtx, summary);
  const orgMemberships = await getApprovedOrgMemberships(userCtx);
  const organisationTraderIds = Array.from(new Set(
    orgMemberships
      .map((membership) => requireString(membership.gre_trader_id))
      .filter(Boolean),
  ));

  let localOfferingQuery = adminClient
    .from("offerings")
    .select(`
      offering_id,
      solution_id,
      trader_id,
      publish_status,
      offering_name,
      offering_category,
      offering_group,
      offering_type,
      tags,
      languages,
      geographies,
      about_offering_text,
      contact_details,
      raw_payload,
      trainer_name,
      trainer_email,
      trainer_phone,
      trainer_details_text,
      duration,
      prerequisites,
      location_availability,
      service_cost,
      product_cost,
      lead_time,
      support_details,
      support_post_service,
      support_post_service_cost,
      delivery_mode,
      certification_offered,
      cost_remarks,
      grade_capacity,
      service_brochure_url,
      product_brochure_url,
      knowledge_content_url,
      gre_link,
      created_at_source,
      updated_at,
      solution:solutions (
        solution_id,
        solution_name,
        about_solution_text,
        solution_image_url,
        raw_payload
      ),
      trader:traders (
        trader_id,
        trader_name,
        organisation_name,
        email,
        mobile,
        poc_name,
        association_status
      )
    `)
    .in("publish_status", ["Published", "MIS Published"]);
  if (organisationTraderIds.length) {
    // Scope at the database before loading nested solution/trader payloads.
    // Filtering after a global limit hid older organisation offerings and made
    // the request slow enough for the browser to abort it.
    localOfferingQuery = localOfferingQuery.in("trader_id", organisationTraderIds);
  }

  // Only released solutions are shown here. Edits are stored as pending
  // approval records and should not appear as live My Solutions cards.
  const [submissionResult, localOfferingResult] = await Promise.all([
    adminClient
      .from("gre_mis_form_submissions")
      .select("*")
      .eq("submission_type", "solution")
      .eq("source_mode", "signed_in")
      .eq("approval_status", "approved")
      .order("created_at", { ascending: false }),
    localOfferingQuery
      .order("updated_at", { ascending: false })
      .limit(organisationTraderIds.length ? 1000 : 500),
  ]);
  if (submissionResult.error) throw new Error(submissionResult.error.message);
  if (localOfferingResult.error) throw new Error(localOfferingResult.error.message);
  const submissions = (submissionResult.data || []).filter((submission: Record<string, unknown>) => {
    return submission.synced_to_gre === true || requireString((submission.payload as Record<string, unknown> | null)?.gre_link);
  });
  const visibleSubmissions = (submissions || []).filter((submission: Record<string, unknown>) => {
    const payload = (submission.payload || {}) as Record<string, unknown>;
    const ownerUserId = requireString(submission.submitter_user_id);
    const ownerEmail = requireString(submission.submitter_email).toLowerCase();
    const ownerMatches = Boolean((userId && ownerUserId === userId) || (userEmail && ownerEmail === userEmail));
    const membershipAllows = membershipMatches(orgMemberships, {
      organisationId: submission.organisation_id,
      organisationNames: [
        submission.organization_name,
        submission.existing_trader_name,
        payload.organization_name,
        payload.organizationName,
      ],
      traderIds: [submission.existing_trader_id, payload.existing_trader_id, payload.existingTraderId],
    });
    return Boolean(ownerMatches || membershipAllows);
  });
  const visibleLocalOfferings = (localOfferingResult.data || []).filter((offering: Record<string, unknown>) => {
    if (isPrivilegedUser && !userOrganisation) return true;
    const traderRow = Array.isArray(offering.trader) ? offering.trader[0] : offering.trader;
    const rawPayload = getStoredPayloadRecord(offering.raw_payload);
    const submitterEmail = requireString(rawPayload.submitter_email || traderRow?.email).toLowerCase();
    const emailAllows = Boolean(userEmail && submitterEmail === userEmail);
    const membershipAllows = membershipMatches(orgMemberships, {
      organisationNames: [
        traderRow?.organisation_name,
        traderRow?.trader_name,
        rawPayload.organization_name,
        rawPayload.organizationName,
      ],
      traderIds: [offering.trader_id, rawPayload.existing_trader_id, rawPayload.existingTraderId],
    });
    return Boolean(emailAllows || membershipAllows);
  });

  // resolve parent submission names for edit chain display
  const parentIds = visibleSubmissions
    .map((s: Record<string, unknown>) => requireString(s.parent_submission_id))
    .filter(Boolean);
  const parentMap: Record<string, string> = {};
  if (parentIds.length) {
    const { data: parents } = await adminClient
      .from("gre_mis_form_submissions")
      .select("id, payload")
      .in("id", parentIds);
    if (parents) {
      for (const p of parents as Array<Record<string, unknown>>) {
        const pPayload = (p.payload || {}) as Record<string, unknown>;
        parentMap[requireString(p.id)] = requireString(pPayload.offering_name || pPayload.solution_name) || "Unknown";
      }
    }
  }

  // Look up offering_ids for approved+synced submissions
  const offeringLookupPromises = visibleSubmissions.map(async (s: Record<string, unknown>) => {
    const traderId = requireString(s.existing_trader_id);
    const sPayload = (s.payload || {}) as Record<string, unknown>;
    const offeringName = requireString(sPayload.offering_name || sPayload.solution_name);
    if (!offeringName) return { id: s.id, offering_id: "", gre_link: "" };

    // Try trader_id + name match first, fall back to name-only match
    let offeringId = "";
    let greLink = "";
    if (traderId) {
      const { data: offering } = await adminClient
        .from("offerings")
        .select("offering_id, gre_link")
        .eq("trader_id", traderId)
        .ilike("offering_name", offeringName)
        .maybeSingle();
      if (offering) {
        offeringId = requireString(offering.offering_id);
        greLink = requireString(offering.gre_link);
      }
    }
    if (!offeringId) {
      const { data: offering } = await adminClient
        .from("offerings")
        .select("offering_id, gre_link")
        .ilike("offering_name", offeringName)
        .limit(1)
        .maybeSingle();
      if (offering) {
        offeringId = requireString(offering.offering_id);
        greLink = requireString(offering.gre_link);
      }
    }
    return { id: s.id, offering_id: offeringId, gre_link: greLink };
  });
  const offeringLookups = await Promise.all(offeringLookupPromises);
  const offeringMap: Record<string, string> = {};
  const greLinkMap: Record<string, string> = {};
  for (const item of offeringLookups) {
    if (item.offering_id) offeringMap[item.id] = item.offering_id;
    if (item.gre_link) greLinkMap[item.id] = item.gre_link;
  }

  return {
    ok: true,
    submissions: [
      ...visibleSubmissions.map((s: Record<string, unknown>) => {
      const sPayload = (s.payload || {}) as Record<string, unknown>;
      return {
        id: s.id,
        submission_type: s.submission_type,
        source_mode: s.source_mode,
        submitter_name: s.submitter_name,
        submitter_email: s.submitter_email,
        organization_name: s.organization_name,
        existing_trader_id: s.existing_trader_id,
        existing_trader_name: s.existing_trader_name,
        org_exists_on_gre: s.org_exists_on_gre,
        approval_status: s.approval_status,
        admin_review_notes: s.admin_review_notes,
        gre_sync_status: s.gre_sync_status,
        synced_to_gre: s.synced_to_gre,
        parent_submission_id: s.parent_submission_id,
        local_edit_version: s.local_edit_version ?? 0,
        conflict_with_gre_sync: s.conflict_with_gre_sync ?? false,
        created_at: s.created_at,
        updated_at: s.updated_at,
        offering_name: requireString(sPayload.offering_name || sPayload.solution_name),
        offering_category: requireString(sPayload.offering_category),
        offering_type: requireString(sPayload.offering_type),
        about_offering_text: requireString(sPayload.about_offering_text || sPayload.about_solution_text),
        tags: Array.isArray(sPayload.tags) ? sPayload.tags : [],
        geographies: Array.isArray(sPayload.geographies) ? sPayload.geographies : [],
        languages: Array.isArray(sPayload.languages) ? sPayload.languages : [],
        location_availability: requireString(sPayload.location_availability),
        contact_details: requireString(sPayload.contact_details || sPayload.product_contact_details),
        trainer_name: requireString(sPayload.trainer_name),
        trainer_email: requireString(sPayload.trainer_email),
        trainer_phone: requireString(sPayload.trainer_phone),
        trainer_details_text: requireString(sPayload.trainer_details_text),
        duration: requireString(sPayload.duration),
        duration_unit: requireString(sPayload.duration_unit),
        prerequisites: requireString(sPayload.prerequisites),
        service_cost: requireString(sPayload.service_cost),
        service_cost_unit: requireString(sPayload.service_cost_unit),
        cost_remarks: requireString(sPayload.cost_remarks),
        support_post_service: requireString(sPayload.support_post_service),
        support_post_service_cost: requireString(sPayload.support_post_service_cost),
        delivery_mode: requireString(sPayload.delivery_mode),
        certification_offered: requireString(sPayload.certification_offered || "Not Provided"),
        grade_capacity: requireString(sPayload.grade_capacity || sPayload.grade_or_capacity),
        product_cost: requireString(sPayload.product_cost || sPayload.cost),
        product_cost_quote_on_scope: requireString(sPayload.product_cost_quote_on_scope),
        lead_time: requireString(sPayload.lead_time),
        support_details: requireString(sPayload.support_details),
        solution_image_url: requireString(sPayload.solution_image_url),
        service_brochure_url: requireString(sPayload.service_brochure_url),
        product_brochure_url: requireString(sPayload.product_brochure_url),
        knowledge_content_url: requireString(sPayload.knowledge_content_url),
        knowledge_video_url: requireString(sPayload.knowledge_video_url),
        knowledge_document_url: requireString(sPayload.knowledge_document_url),
        parent_name: parentMap[requireString(s.parent_submission_id)] || "",
        offering_id: offeringMap[requireString(s.id)] || "",
        gre_link: greLinkMap[requireString(s.id)] || "",
      };
      }),
      ...visibleLocalOfferings.map((offering: Record<string, unknown>) => localOfferingToMySolutionRecord(offering)),
    ],
  };
}

async function getGreOfferingSubtypes(payload: Record<string, unknown>) {
  const sessionId = await loginToGre();
  const category = requireString(payload.category).toLowerCase();
  const parentCode = category === "service"
    ? "OFFERINGS.SERVICE_OFFERINGS"
    : category === "knowledge"
      ? "OFFERINGS.KNOWLEDGE_OFFERINGS"
      : "OFFERINGS.PRODUCT_OFFERINGS";
  const options = await fetchGreProductRefHierarchy(parentCode, sessionId);
  return {
    parentCode,
    options: options.map((option) => ({
      code: extractGreRefDataCode(option),
      name: extractGreEntityName(option),
    })),
  };
}

async function submitSignedInEdit(
  parentSubmissionId: string,
  updatedPayload: Record<string, unknown>,
  userCtx: { user: Record<string, unknown> },
  grameeeUserSummary: unknown = null,
) {
  if (!parentSubmissionId) throw new Error("Parent submission ID is required.");
  const userId = requireString(userCtx.user.id);
  const userEmail = requireString(userCtx.user.email).toLowerCase();
  if (!userId && !userEmail) throw new Error("User identity not found.");
  const summary = grameeeUserSummary && typeof grameeeUserSummary === "object"
    ? grameeeUserSummary as Record<string, unknown>
    : {};
  const orgMemberships = await getApprovedOrgMemberships(userCtx);

  if (parentSubmissionId.startsWith("local:")) {
    const localOfferingId = requireString(parentSubmissionId.replace(/^local:/, ""));
    const { data: offering, error: offeringError } = await adminClient
      .from("offerings")
      .select("*, solution:solutions(*), trader:traders(*)")
      .eq("offering_id", localOfferingId)
      .maybeSingle();
    if (offeringError) throw new Error(offeringError.message);
    if (!offering) throw new Error("Local solution not found.");
    if (requireString(offering.publish_status) !== "MIS Published") {
      throw new Error("Only published local GramEEE solutions can be edited from My Solutions.");
    }

    const traderRow = Array.isArray(offering.trader) ? offering.trader[0] : offering.trader;
    const solutionRow = Array.isArray(offering.solution) ? offering.solution[0] : offering.solution;
    const offeringPayload = getStoredPayloadRecord(offering.raw_payload);
    const solutionPayload = getStoredPayloadRecord(solutionRow?.raw_payload);
    const originalPayload = Object.keys(offeringPayload).length ? offeringPayload : solutionPayload;
    const ownerEmail = requireString(originalPayload.submitter_email || traderRow?.email).toLowerCase();
    const privileged = isPrivilegedMySolutionsUser(userCtx, summary);
    const traderOrg = normalizeOrgForMatch(traderRow?.organisation_name || traderRow?.trader_name);
    const payloadOrg = normalizeOrgForMatch(originalPayload.organization_name || originalPayload.organizationName);
    const updatedOrg = normalizeOrgForMatch(updatedPayload.organization_name || updatedPayload.organizationName);
    const emailMatches = Boolean(ownerEmail && userEmail && ownerEmail === userEmail);
    const memberCanEdit = membershipMatches(orgMemberships, {
      organisationNames: [traderOrg, payloadOrg, updatedOrg],
      traderIds: [offering.trader_id, originalPayload.existing_trader_id, originalPayload.existingTraderId],
    }, "org_editor");
    if (!privileged && !emailMatches && !memberCanEdit) {
      throw new Error("Local solution not found or access denied.");
    }

    const mergedPayload = {
      ...originalPayload,
      ...updatedPayload,
      local_parent_offering_id: localOfferingId,
      local_parent_solution_id: requireString(offering.solution_id),
      local_parent_trader_id: requireString(offering.trader_id),
      edit_source: "local_mis_offering",
    };
    const organizationName = requireString(updatedPayload.organization_name || originalPayload.organization_name || traderRow?.organisation_name || traderRow?.trader_name);
    const organisationId = await ensureGreMisOrganisation(organizationName, offering.trader_id, "local_mis_offering_edit");
    const submitterName = requireString(updatedPayload.submitter_name || originalPayload.submitter_name || traderRow?.poc_name || userCtx.user.full_name);
    const submitterEmail = requireString(updatedPayload.submitter_email || originalPayload.submitter_email || traderRow?.email || userEmail).toLowerCase();
    const submitterPhone = requireString(updatedPayload.submitter_phone || originalPayload.submitter_phone || traderRow?.mobile);
    const { data, error } = await adminClient
      .from("gre_mis_form_submissions")
      .insert({
        submission_type: "solution",
        source_mode: "signed_in_edit",
        submitter_name: submitterName || null,
        submitter_email: submitterEmail || null,
        submitter_phone: submitterPhone || null,
        submitter_user_id: userId || null,
        organization_name: organizationName,
        organisation_id: organisationId || null,
        existing_trader_id: requireString(offering.trader_id) || null,
        existing_trader_name: organizationName || null,
        org_exists_on_gre: Boolean(requireString(offering.trader_id)),
        payload: mergedPayload,
        parent_submission_id: null,
        local_edit_version: 1,
        approval_status: "pending_admin",
        gre_sync_status: "pending_admin_review",
        gre_sync_message: "Local GramEEE solution edit is waiting for admin approval.",
      })
      .select("id")
      .single();
    if (error) throw new Error(error.message);

    return { ok: true, id: data.id, version: 1, message: "Edit submitted for admin approval." };
  }

  // Fetch parent to validate ownership and get current version
  const parentQuery = adminClient
    .from("gre_mis_form_submissions")
    .select("*")
    .eq("id", parentSubmissionId)
    .eq("submission_type", "solution");
  const { data: parent } = await parentQuery.single();
  if (!parent) throw new Error("Parent submission not found or access denied.");

  const parentPayload = (parent.payload || {}) as Record<string, unknown>;
  const parentOwnerMatches = Boolean(
    (userId && requireString(parent.submitter_user_id) === userId) ||
    (userEmail && requireString(parent.submitter_email).toLowerCase() === userEmail),
  );
  const parentMemberCanEdit = membershipMatches(orgMemberships, {
    organisationId: parent.organisation_id,
    organisationNames: [
      parent.organization_name,
      parent.existing_trader_name,
      parentPayload.organization_name,
      parentPayload.organizationName,
    ],
    traderIds: [parent.existing_trader_id, parentPayload.existing_trader_id, parentPayload.existingTraderId],
  }, "org_editor");
  if (!isPrivilegedMySolutionsUser(userCtx, summary) && !parentOwnerMatches && !parentMemberCanEdit) {
    throw new Error("Parent submission not found or access denied.");
  }
  const currentVersion = (parent.local_edit_version ?? 0) as number + 1;

  // Merge: updatedPayload overrides parentPayload
  const mergedPayload = { ...parentPayload, ...updatedPayload };

  const { data, error } = await adminClient
    .from("gre_mis_form_submissions")
    .insert({
      submission_type: "solution",
      source_mode: "signed_in_edit",
      submitter_name: requireString(updatedPayload.submitter_name || parent.submitter_name || userCtx.user.full_name),
      submitter_email: requireString((updatedPayload.submitter_email || parent.submitter_email || userEmail)).toLowerCase(),
      submitter_phone: requireString(updatedPayload.submitter_phone || parent.submitter_phone),
      submitter_user_id: userId || parent.submitter_user_id || null,
      organization_name: requireString(updatedPayload.organization_name || parent.organization_name),
      organisation_id: requireString(parent.organisation_id) || await ensureGreMisOrganisation(
        updatedPayload.organization_name || parent.organization_name,
        updatedPayload.existing_trader_id || parent.existing_trader_id,
        "signed_in_solution_edit",
      ) || null,
      existing_trader_id: requireString(updatedPayload.existing_trader_id || parent.existing_trader_id),
      existing_trader_name: requireString(updatedPayload.existing_trader_name || parent.existing_trader_name),
      org_exists_on_gre: parent.org_exists_on_gre ?? false,
      payload: mergedPayload,
      parent_submission_id: parentSubmissionId,
      local_edit_version: currentVersion,
      approval_status: "pending_admin",
      gre_sync_status: "pending_admin_review",
      gre_sync_message: "Local edit is waiting for admin approval.",
    })
    .select("id")
    .single();
  if (error) throw new Error(error.message);

  return { ok: true, id: data.id, version: currentVersion, message: "Edit submitted for approval." };
}

async function fetchMyHelpRequests(userCtx: { user: Record<string, unknown> }, grameeeUserSummary: unknown = null) {
  const userId = requireString(userCtx.user.id);
  const userEmail = requireString(userCtx.user.email).toLowerCase();
  if (!userId && !userEmail) throw new Error("User identity not found.");
  const orgMemberships = await getApprovedOrgMemberships(userCtx);
  const [needResult, submissionResult] = await Promise.all([
    adminClient
      .from("gre_mis_needs")
      .select("*")
      .eq("approval_status", "approved")
      .eq("source_kind", "shared_form_submission")
      .order("updated_at", { ascending: false })
      .limit(500),
    adminClient
      .from("gre_mis_form_submissions")
      .select("id, target_need_id, submitter_user_id, submitter_email, submitter_name, submitter_phone, organization_name, organisation_id, payload, created_at, updated_at")
      .eq("submission_type", "need")
      .eq("approval_status", "approved")
      .not("target_need_id", "is", null)
      .order("updated_at", { ascending: false })
      .limit(500),
  ]);
  if (needResult.error) throw new Error(needResult.error.message);
  if (submissionResult.error) throw new Error(submissionResult.error.message);
  const submissionByNeed = new Map<string, Record<string, unknown>>();
  for (const submission of submissionResult.data || []) {
    const record = submission as Record<string, unknown>;
    const needId = requireString(record.target_need_id);
    if (needId && !submissionByNeed.has(needId)) submissionByNeed.set(needId, record);
  }
  const requests = (needResult.data || [])
    .map((need: Record<string, unknown>) => {
      const linked = submissionByNeed.get(requireString(need.id));
      const payload = linked?.payload && typeof linked.payload === "object" ? linked.payload as Record<string, unknown> : {};
      return { need, linked, payload };
    })
    .filter(({ need, linked, payload }) => {
      const orgMatches = membershipMatches(orgMemberships, {
        organisationId: need.organisation_id || linked?.organisation_id,
        organisationNames: [
          need.organization_name,
          linked?.organization_name,
          payload.organization_name,
        ],
        traderIds: [payload.existing_trader_id, payload.existingTraderId],
      });
      const emailMatches = userEmail
        ? [
          requireString(need.seeker_email).toLowerCase(),
          requireString(linked?.submitter_email).toLowerCase(),
          requireString(payload.seeker_email || payload.contact_email || payload.submitter_email).toLowerCase(),
        ].some((value) => value === userEmail)
        : false;
      const userMatches = userId && requireString(linked?.submitter_user_id) === userId;
      return Boolean(orgMatches || emailMatches || userMatches);
    })
    .map(({ need, linked, payload }) => ({
      id: requireString(need.id),
      submission_id: requireString(linked?.id),
      organization_name: requireString(need.organization_name || linked?.organization_name || payload.organization_name),
      contact_person: requireString(need.contact_person || payload.contact_person || linked?.submitter_name),
      seeker_email: requireString(need.seeker_email || payload.seeker_email || linked?.submitter_email).toLowerCase(),
      seeker_phone: requireString(need.seeker_phone || payload.seeker_phone || linked?.submitter_phone),
      problem_statement: requireString(need.problem_statement || payload.problem_statement),
      status: requireString(need.status),
      internal_status: requireString(need.internal_status),
      next_action: requireString(need.next_action),
      curation_notes: requireString(need.curation_notes),
      curated_need: asStringArray(need.curated_need),
      ai_thematic_area: requireString(need.ai_thematic_area),
      submitted_thematic_area: requireString(need.submitted_thematic_area || payload.thematic_area),
      submitted_offering_category: requireString(need.submitted_offering_category || payload.offering_category),
      submitted_offering_type: requireString(need.submitted_offering_type || payload.offering_type),
      submitted_keywords: asStringArray(need.submitted_keywords || payload.keywords),
      deployment_locations: asStringArray(need.deployment_locations || payload.deployment_locations),
      demand_broadcast_needed: parseBoolean(need.demand_broadcast_needed ?? payload.demand_broadcast_needed) ?? false,
      solutions_shared_count: parseNumber(need.solutions_shared_count, 0),
      requested_on: need.requested_on || linked?.created_at || null,
      updated_at: need.updated_at || linked?.updated_at || null,
      gre_writeback_pending: false,
    }));
  return { ok: true, requests };
}

async function submitSignedInNeedEdit(
  needId: string,
  updatedPayload: Record<string, unknown>,
  userCtx: { user: Record<string, unknown> },
) {
  const normalizedNeedId = requireString(needId);
  if (!normalizedNeedId) throw new Error("Need ID is required.");
  const userId = requireString(userCtx.user.id);
  const userEmail = requireString(userCtx.user.email).toLowerCase();
  if (!userId && !userEmail) throw new Error("User identity not found.");
  const { data: need, error } = await adminClient
    .from("gre_mis_needs")
    .select("*")
    .eq("id", normalizedNeedId)
    .eq("source_kind", "shared_form_submission")
    .maybeSingle();
  if (error) throw new Error(error.message);
  if (!need) throw new Error("Help request not found.");
  const actorRole = requireString(userCtx.user.role).toLowerCase();
  const ownsByEmail = userEmail && requireString(need.seeker_email).toLowerCase() === userEmail;
  const ownsByUserId = userId && requireString(need.submitter_user_id) === userId;
  const privilegedActor = actorRole === "admin" || actorRole === "moderator";
  const orgMemberships = await getApprovedOrgMemberships(userCtx);
  const memberCanEdit = membershipMatches(orgMemberships, {
    organisationId: need.organisation_id,
    organisationNames: [need.organization_name, updatedPayload.organization_name],
    traderIds: [updatedPayload.existing_trader_id, updatedPayload.existingTraderId],
  }, "org_editor");
  if (!privilegedActor && !ownsByEmail && !ownsByUserId && !memberCanEdit) {
    throw new Error("Help request not found or access denied.");
  }
  const submitterEmail = requireString(updatedPayload.seeker_email || need.seeker_email || userEmail).toLowerCase();
  const editPayload = {
    organization_name: requireString(updatedPayload.organization_name || need.organization_name),
    contact_person: requireString(updatedPayload.contact_person || need.contact_person),
    seeker_email: submitterEmail,
    seeker_phone: requireString(updatedPayload.seeker_phone || need.seeker_phone),
    problem_statement: requireString(updatedPayload.problem_statement || need.problem_statement),
    deployment_locations: uniqueStrings(asStringArray(updatedPayload.deployment_locations || need.deployment_locations)),
    keywords: uniqueStrings(asStringArray(updatedPayload.keywords || updatedPayload.submitted_keywords || need.submitted_keywords)),
    thematic_area: requireString(updatedPayload.thematic_area || updatedPayload.submitted_thematic_area || need.submitted_thematic_area || need.ai_thematic_area),
    offering_category: requireString(updatedPayload.offering_category || updatedPayload.submitted_offering_category || need.submitted_offering_category),
    offering_type: requireString(updatedPayload.offering_type || updatedPayload.submitted_offering_type || need.submitted_offering_type),
    demand_broadcast_needed: parseBoolean(updatedPayload.demand_broadcast_needed) ?? parseBoolean(need.demand_broadcast_needed) ?? false,
    local_parent_need_id: normalizedNeedId,
    gre_writeback_requested: false,
  };
  const organisationId = requireString(need.organisation_id) || await ensureGreMisOrganisation(
    editPayload.organization_name,
    updatedPayload.existing_trader_id || updatedPayload.existingTraderId,
    "signed_in_need_edit",
  );
  const { data, error: insertError } = await adminClient
    .from("gre_mis_form_submissions")
    .insert({
      submission_type: "need",
      source_mode: "signed_in_edit",
      submitter_name: requireString(editPayload.contact_person || userCtx.user.full_name),
      submitter_email: submitterEmail || userEmail || null,
      submitter_phone: requireString(editPayload.seeker_phone) || null,
      submitter_user_id: userId || null,
      organization_name: requireString(editPayload.organization_name),
      organisation_id: organisationId || null,
      payload: editPayload,
      parent_submission_id: null,
      target_need_id: normalizedNeedId,
      approval_status: "pending_admin",
      gre_sync_status: "pending_admin_review",
      gre_sync_message: "Help request edit is waiting for admin approval. GRE website write-back is not enabled yet.",
    })
    .select("id")
    .single();
  if (insertError) throw new Error(insertError.message);
  return { ok: true, id: data.id, message: "Help request edit submitted for admin approval." };
}

async function sendHelpRequestUpdateApprovedEmail(need: Record<string, unknown>, actorEmail: string) {
  if (!helpGmailRefreshToken) return { ok: false, reason: "Help mailbox is not configured." };
  const seekerEmail = requireString(need.seeker_email).toLowerCase();
  if (!seekerEmail) return { ok: false, reason: "No seeker email." };
  const curatorEmail = requireString(need.curator_email || need.assigned_curator_email || actorEmail).toLowerCase();
  const subject = `Help request updated: ${requireString(need.id)}`;
  const body = [
    `Hello ${requireString(need.contact_person) || requireString(need.organization_name) || "there"},`,
    "",
    "Your GramEEE help request has been updated after admin review.",
    "",
    `Request: ${requireString(need.problem_statement)}`,
    `Status: ${requireString(need.status) || "Under curation"}`,
    `Next action: ${requireString(need.next_action) || "The GRE team will continue curation."}`,
    "",
    "GRE website write-back is currently held pending final validation.",
    "",
    "Regards,",
    "Team GRE",
  ].join("\n");
  return sendEmail({
    to: seekerEmail,
    cc: curatorEmail && curatorEmail !== seekerEmail ? curatorEmail : undefined,
    subject,
    body,
    mailbox: "help",
  });
}

function appendSeekerCommentToCurationNotes(existingNotes: unknown, comment: string, actorLabel: string) {
  const cleanComment = requireString(comment);
  if (!cleanComment) return requireString(existingNotes);
  const stamp = new Date().toLocaleString("en-IN", { timeZone: "Asia/Kolkata", hour12: false });
  const block = [
    "",
    "Seeker Comments",
    `${stamp} - ${actorLabel || "Solution seeker"}`,
    cleanComment,
  ].join("\n");
  return [requireString(existingNotes), block].filter(Boolean).join("\n\n").trim();
}

async function submitHelpRequestCurationComment(
  needId: string,
  comment: string,
  userCtx: { user: Record<string, unknown> },
) {
  const normalizedNeedId = requireString(needId);
  const cleanComment = requireString(comment);
  if (!normalizedNeedId) throw new Error("Need ID is required.");
  if (!cleanComment) throw new Error("Comment is required.");
  const userId = requireString(userCtx.user.id);
  const userEmail = requireString(userCtx.user.email).toLowerCase();
  const { data: need, error } = await adminClient
    .from("gre_mis_needs")
    .select("*, gre_mis_curators:curator_id(user_id, email, display_name)")
    .eq("id", normalizedNeedId)
    .eq("source_kind", "shared_form_submission")
    .maybeSingle();
  if (error) throw new Error(error.message);
  if (!need) throw new Error("Help request not found.");

  const actorRole = requireString(userCtx.user.role).toLowerCase();
  const ownsByEmail = userEmail && requireString(need.seeker_email).toLowerCase() === userEmail;
  const ownsByUserId = userId && requireString(need.submitter_user_id) === userId;
  const privilegedActor = actorRole === "admin" || actorRole === "moderator";
  if (!privilegedActor && !ownsByEmail && !ownsByUserId) {
    throw new Error("Help request not found or access denied.");
  }

  const actorLabel =
    requireString(userCtx.user.full_name) ||
    requireString(userCtx.user.first_name) ||
    requireString(need.contact_person) ||
    requireString(need.organization_name) ||
    userEmail;
  const nextNotes = appendSeekerCommentToCurationNotes(need.curation_notes, cleanComment, actorLabel);
  const { error: updateError } = await adminClient
    .from("gre_mis_needs")
    .update({
      curation_notes: nextNotes || null,
      updated_at: new Date().toISOString(),
    })
    .eq("id", normalizedNeedId);
  if (updateError) throw new Error(updateError.message);

  await adminClient
    .from("gre_mis_form_submissions")
    .update({
      gre_sync_message: "Seeker comments were appended to curation notes.",
      updated_at: new Date().toISOString(),
    })
    .eq("target_need_id", normalizedNeedId)
    .eq("submission_type", "need");

  const curator = Array.isArray(need.gre_mis_curators) ? need.gre_mis_curators[0] : need.gre_mis_curators;
  const curatorEmail = requireString(curator?.email || need.curator_email || need.assigned_curator_email).toLowerCase();
  if (curatorEmail && helpGmailRefreshToken) {
    await sendEmail({
      to: curatorEmail,
      cc: userEmail || undefined,
      subject: `Seeker comments updated for ${requireString(need.organization_name) || normalizedNeedId}`,
      body: [
        `Hello ${requireString(curator?.display_name) || "Curator"},`,
        "",
        `${actorLabel} has updated comments in the curation section for this help request.`,
        "",
        `Need: ${requireString(need.problem_statement)}`,
        "",
        "Updated Curation Notes:",
        nextNotes,
        "",
        "Regards,",
        "Team GRE",
      ].join("\n"),
      mailbox: "help",
    });
  }

  return { ok: true, curation_notes: nextNotes, message: "Comments saved and curator notification triggered." };
}

async function fetchSolutionOutreach(userCtx: { user: Record<string, unknown> }) {
  const userId = requireString(userCtx.user.id);
  const userEmail = requireString(userCtx.user.email).toLowerCase();
  if (!userId && !userEmail) throw new Error("User identity not found.");

  // Get user's submission IDs and offering IDs
  const subQuery = adminClient
    .from("gre_mis_form_submissions")
    .select("id, organisation_id, organization_name, existing_trader_id, existing_trader_name, submitter_user_id, submitter_email, payload")
    .eq("submission_type", "solution")
    .limit(500);
  const { data: submissions } = await subQuery;
  if (!submissions) return { ok: true, offering_views: [], email_logs: [] };
  const orgMemberships = await getApprovedOrgMemberships(userCtx);
  const visibleSubmissions = (submissions as Array<Record<string, unknown>>).filter((submission) => {
    const payload = (submission.payload || {}) as Record<string, unknown>;
    const ownerMatches = Boolean(
      (userId && requireString(submission.submitter_user_id) === userId) ||
      (userEmail && requireString(submission.submitter_email).toLowerCase() === userEmail),
    );
    const membershipAllows = membershipMatches(orgMemberships, {
      organisationId: submission.organisation_id,
      organisationNames: [
        submission.organization_name,
        submission.existing_trader_name,
        payload.organization_name,
        payload.organizationName,
      ],
      traderIds: [submission.existing_trader_id, payload.existing_trader_id, payload.existingTraderId],
    });
    return ownerMatches || membershipAllows;
  });

  const submissionIds = visibleSubmissions.map((s) => s.id);
  const traderEmails = visibleSubmissions
    .map((s) => {
      const p = (s.payload || {}) as Record<string, unknown>;
      return requireString(p.submitter_email || s.submitter_email);
    })
    .filter(Boolean);
  const submitterEmails = visibleSubmissions
    .map((s) => requireString(s.submitter_email))
    .filter(Boolean);
  const allEmails = [...new Set([...traderEmails, ...submitterEmails, userEmail])];

  // Fetch offering views for these submissions
  let offeringViews: Array<Record<string, unknown>> = [];
  if (submissionIds.length) {
    const { data: views } = await adminClient
      .from("gre_mis_offering_views")
      .select("*")
      .in("submission_id", submissionIds)
      .order("viewed_at", { ascending: false });
    if (views) offeringViews = views as Array<Record<string, unknown>>;
  }

  // Fetch email log entries where user's contact emails appear
  let emailLogs: Array<Record<string, unknown>> = [];
  if (allEmails.length) {
    const { data: emails } = await adminClient
      .from("gre_mis_email_log")
      .select("*")
      .in("recipient_email", allEmails)
      .order("sent_at", { ascending: false })
      .limit(50);
    if (emails) emailLogs = emails as Array<Record<string, unknown>>;
  }

  return { ok: true, offering_views: offeringViews, email_logs: emailLogs };
}

async function deleteMySubmission(submissionId: string, userCtx: { user: Record<string, unknown> }) {
  const userId = requireString(userCtx.user.id);
  const userEmail = requireString(userCtx.user.email).toLowerCase();
  if (!submissionId) throw new Error("Submission ID required.");

  // Verify ownership and only allow deletion of pending_admin submissions
  const query = adminClient
    .from("gre_mis_form_submissions")
    .select("id, approval_status, submitter_user_id, submitter_email, organization_name, organisation_id, existing_trader_id, existing_trader_name, payload")
    .eq("id", submissionId)
    .eq("submission_type", "solution");
  const { data: sub } = await query.single();
  if (!sub) throw new Error("Submission not found or access denied.");
  if (sub.approval_status !== "pending_admin") throw new Error("Only pending submissions can be deleted.");
  const payload = (sub.payload || {}) as Record<string, unknown>;
  const ownsByUser = Boolean(
    (userId && requireString(sub.submitter_user_id) === userId) ||
    (userEmail && requireString(sub.submitter_email).toLowerCase() === userEmail),
  );
  const orgMemberships = await getApprovedOrgMemberships(userCtx);
  const orgAdminCanDelete = membershipMatches(orgMemberships, {
    organisationId: sub.organisation_id,
    organisationNames: [
      sub.organization_name,
      sub.existing_trader_name,
      payload.organization_name,
      payload.organizationName,
    ],
    traderIds: [sub.existing_trader_id, payload.existing_trader_id, payload.existingTraderId],
  }, "org_admin");
  if (!ownsByUser && !orgAdminCanDelete) {
    throw new Error("Submission not found or access denied.");
  }

  const { error } = await adminClient.from("gre_mis_form_submissions").delete().eq("id", submissionId);
  if (error) throw new Error(error.message);
  return { ok: true, message: "Submission deleted." };
}

async function resolveEditConflict(
  submissionId: string,
  decision: string,
  reviewNotes: string,
  actorEmail: string,
) {
  const normalizedDecision = requireString(decision).toLowerCase();
  if (!["approve", "reject"].includes(normalizedDecision)) throw new Error("Decision must be 'approve' or 'reject'.");

  const { data: submission, error } = await adminClient
    .from("gre_mis_form_submissions")
    .select("*")
    .eq("id", submissionId)
    .single();
  if (error || !submission) throw new Error(error?.message || "Edit submission not found.");
  if (requireString(submission.source_mode) !== "signed_in_edit") throw new Error("Submission is not an edit.");
  if (!submission.conflict_with_gre_sync) throw new Error("Submission is not flagged as conflicting.");

  if (normalizedDecision === "reject") {
    // Reject: delete the edit submission, GRE version wins
    const { error: delError } = await adminClient
      .from("gre_mis_form_submissions")
      .delete()
      .eq("id", submissionId);
    if (delError) throw new Error(delError.message);
    return { ok: true, decision: "rejected", message: "Edit rejected; GRE version retained." };
  }

  // Approve: clear conflict flag, update parent to use edit payload
  const parentId = requireString(submission.parent_submission_id);
  if (parentId) {
    const { error: parentError } = await adminClient
      .from("gre_mis_form_submissions")
      .update({
        payload: submission.payload,
        conflict_with_gre_sync: false,
        gre_sync_status: "pending_admin_review",
        gre_sync_message: "Edit approved by admin; awaiting GRE sync.",
        admin_review_notes: reviewNotes || "Edit conflict resolved by admin.",
      })
      .eq("id", parentId);
    if (parentError) throw new Error(parentError.message);

    // Mark the edit as approved
    await adminClient
      .from("gre_mis_form_submissions")
      .update({
        approval_status: "approved",
        conflict_with_gre_sync: false,
        admin_review_notes: reviewNotes || "Edit approved.",
        reviewed_by_email: actorEmail,
        reviewed_at: new Date().toISOString(),
      })
      .eq("id", submissionId);
  }

  return { ok: true, decision: "approved", message: "Edit approved; conflict resolved." };
}

Deno.serve(async (req) => {
  if (req.method === "OPTIONS") {
    return new Response("ok", { headers: corsHeaders });
  }

  try {
    const payload = (await req.json().catch(() => ({}))) as Record<string, unknown>;
    const action = requireString(payload.action);

    if (action === "searchLgdGeographies") {
      return jsonResponse(await searchLgdGeographies(requireString(payload.query)));
    }

    if (action === "translateTextBatch") {
      const texts = asStringArray(payload.texts);
      const source = requireString(payload.source) || "en";
      const target = requireString(payload.target) || "hi";
      return jsonResponse({
        ok: true,
        translations: await Promise.all(
          texts.map(async (text) => ({
            sourceText: text,
            translatedText: await translateTextWithLibreTranslate(text, source, target),
          })),
        ),
      });
    }

    if (action === "suggestSolutionTags") {
      return jsonResponse(await suggestSolutionTags(
        (payload.payload && typeof payload.payload === "object") ? payload.payload as Record<string, unknown> : {},
      ));
    }

    if (action === "suggestNeedTags") {
      return jsonResponse(await suggestNeedTags(
        (payload.payload && typeof payload.payload === "object") ? payload.payload as Record<string, unknown> : {},
      ));
    }

    if (action === "userLogin") {
      return jsonResponse(await userLogin(requireString(payload.identifier), requireString(payload.password)));
    }

    if (action === "bridgeGrameeeSession") {
      return jsonResponse(await bridgeGrameeeSession(requireString(payload.grameeeAccessToken)));
    }

    if (action === "registerUser") {
      return jsonResponse(await registerUser(payload));
    }

    if (action === "requestPasswordReset") {
      return jsonResponse(await requestPasswordReset(requireString(payload.email)));
    }

      if (action === "submitSharedForm") {
        return jsonResponse(await submitFormSubmission(
          requireString(payload.submissionType),
          (payload.payload && typeof payload.payload === "object") ? payload.payload as Record<string, unknown> : {},
          requireString(payload.sourceMode) || "shared_link",
          null,
        ));
      }

    if (action === "resetPassword") {
      return jsonResponse(await resetPassword(requireString(payload.email), requireString(payload.code), requireString(payload.newPassword)));
    }

    if (action === "adminLogin") {
      return jsonResponse(await adminLogin(requireString(payload.username), requireString(payload.password)));
    }

    if (action === "validateUserSession") {
      const userCtx = await requireUserSession(req, requireString(payload.userSessionToken));
      return jsonResponse({
        ok: true,
        user: {
          id: userCtx.user.id,
          username: userCtx.user.username,
          email: userCtx.user.email,
          firstName: userCtx.user.first_name,
          fullName: userCtx.user.full_name,
          phone: userCtx.user.phone,
          role: userCtx.user.role,
          mustChangePassword: userCtx.user.must_change_password,
        },
      });
    }

    if (action === "validateAdminSession") {
      const session = await requireAdminSession(req, requireString(payload.adminSessionToken));
      return jsonResponse({ ok: true, username: session.user.username, email: session.admin.email });
    }

    if (action === "userLogout") {
      return jsonResponse(await userLogout(
        requireString(payload.userSessionToken) ||
        requireString(payload.adminSessionToken) ||
        requireString(req.headers.get("x-gre-user-session")) ||
        requireString(req.headers.get("x-gre-admin-session")),
      ));
    }

    if (action === "adminLogout") {
      return jsonResponse(await adminLogout(requireString(payload.adminSessionToken) || requireString(req.headers.get("x-gre-admin-session"))));
    }

    if (action === "submitUpdateRequest") {
      return jsonResponse(await submitUpdateRequest(payload));
    }

    if (action === "sendNeedSeekerIntro") {
      return jsonResponse(await sendNeedSeekerIntro(
        requireString(payload.needId),
        requireString(payload.grameeeAccessToken),
        payload.grameeeUserSummary,
      ));
    }

    if (action === "previewNeedSeekerIntro") {
      return jsonResponse(await buildNeedSeekerIntroDraft(
        requireString(payload.needId),
        requireString(payload.grameeeAccessToken),
        payload.grameeeUserSummary,
      ));
    }

    if (action === "__debugNeedSyncService") {
      return jsonResponse(await debugGreNeedSyncService(requireString(payload.needId)));
    }

    if (action === "recordExternalSolutionDeliveryImpact") {
      return jsonResponse(await recordExternalSolutionDeliveryImpact(payload));
    }

    const userCtx = await requireUserSessionFromRequest(
      req,
      payload,
      requireString(payload.userSessionToken) || requireString(payload.adminSessionToken),
    );
    const actorEmail = requireString(userCtx.user.email).toLowerCase();
    const actorName = requireString(userCtx.user.full_name) || requireString(userCtx.user.first_name) || actorEmail;

    if (action === "changePassword") {
      return jsonResponse(await changePassword(userCtx, requireString(payload.currentPassword), requireString(payload.newPassword)));
    }

    if (action === "sendCuratorMessage") {
      return jsonResponse(await sendCuratorMessage(
        requireString(payload.needId),
        actorName,
        actorEmail,
        requireString(payload.message),
      ));
    }

    if (action === "submitSignedInForm") {
      return jsonResponse(await submitFormSubmission(
        requireString(payload.submissionType),
        (payload.payload && typeof payload.payload === "object") ? payload.payload as Record<string, unknown> : {},
        "signed_in",
        userCtx,
      ));
    }

    if (action === "fetchMySolutions") {
      return jsonResponse(await fetchMySolutions(userCtx, payload.grameeeUserSummary));
    }

    if (action === "fetchMyHelpRequests") {
      return jsonResponse(await fetchMyHelpRequests(userCtx, payload.grameeeUserSummary));
    }

    if (action === "fetchOrganisationMemberships") {
      return jsonResponse(await fetchOrganisationMemberships(userCtx));
    }

    if (action === "updateOrganisationMembership") {
      return jsonResponse(await updateOrganisationMembership(payload, userCtx));
    }

    if (action === "fetchMyOrganisationAccess") {
      return jsonResponse(await fetchMyOrganisationAccess(userCtx));
    }

    if (action === "updateMyOrganisationMember") {
      return jsonResponse(await updateMyOrganisationMember(payload, userCtx));
    }

    if (action === "submitSignedInEdit") {
      return jsonResponse(await submitSignedInEdit(
        requireString(payload.parentSubmissionId),
        (payload.payload && typeof payload.payload === "object") ? payload.payload as Record<string, unknown> : {},
        userCtx,
        payload.grameeeUserSummary,
      ));
    }

    if (action === "submitSignedInNeedEdit") {
      return jsonResponse(await submitSignedInNeedEdit(
        requireString(payload.needId),
        (payload.payload && typeof payload.payload === "object") ? payload.payload as Record<string, unknown> : {},
        userCtx,
      ));
    }

    if (action === "submitHelpRequestCurationComment") {
      return jsonResponse(await submitHelpRequestCurationComment(
        requireString(payload.needId),
        requireString(payload.comment),
        userCtx,
      ));
    }

    if (action === "fetchSolutionOutreach") {
      return jsonResponse(await fetchSolutionOutreach(userCtx));
    }

    if (action === "deleteMySubmission") {
      return jsonResponse(await deleteMySubmission(requireString(payload.submissionId), userCtx));
    }

    if (action === "directCuratorUpdate") {
      assertRoles(userCtx, ["curator", "moderator", "admin"], "Curator, moderator, or admin access is required.");
      return jsonResponse(await directCuratorUpdate(payload, userCtx));
    }

    if (action === "sendProviderIntro") {
      assertRoles(userCtx, ["curator", "moderator", "admin"], "Curator, moderator, or admin access is required.");
      return jsonResponse(await sendProviderIntro(
        requireString(payload.needId),
        requireString(payload.providerEmail),
        {
          id: requireString(userCtx.user.id),
          name: actorName,
          email: actorEmail,
          role: requireString(userCtx.user.role),
        },
        requireString(payload.providerName),
        requireString(payload.offeringId),
        (payload.mailDraft && typeof payload.mailDraft === "object") ? payload.mailDraft as Record<string, unknown> : null,
      ));
    }

    if (action === "sendSolutionSeekerIntro") {
      assertRoles(userCtx, ["curator", "moderator", "admin"], "Curator, moderator, or admin access is required.");
      return jsonResponse(await sendSolutionSeekerIntro(
        requireString(payload.needId),
        requireString(payload.providerEmail),
        {
          id: requireString(userCtx.user.id),
          name: actorName,
          email: actorEmail,
          role: requireString(userCtx.user.role),
        },
        requireString(payload.providerName),
        requireString(payload.offeringId),
        (payload.mailDraft && typeof payload.mailDraft === "object") ? payload.mailDraft as Record<string, unknown> : null,
      ));
    }

    if (action === "rejectNeedSuggestedQuestions") {
      assertRoles(userCtx, ["curator", "moderator", "admin"], "Curator, moderator, or admin access is required.");
      return jsonResponse(await rejectSuggestedQuestionsForNeed(requireString(payload.needId), actorEmail));
    }

    if (action === "downloadSeekerRequestTracker") {
      assertRoles(userCtx, ["curator", "moderator", "admin"], "Curator, moderator, or admin access is required.");
      return jsonResponse(await downloadSeekerRequestTracker(requireString(payload.seekerKey), Boolean(payload.includeClosed)));
    }

    if (action === "downloadCuratorRequestTracker") {
      assertRoles(userCtx, ["curator", "moderator", "admin"], "Curator, moderator, or admin access is required.");
      return jsonResponse(await downloadCuratorRequestTracker(requireString(payload.curatorId), Boolean(payload.includeClosed)));
    }

    if (action === "getMailTemplates") {
      assertRoles(userCtx, ["moderator", "admin"], "Moderator or admin access is required.");
      return jsonResponse(await getGreMailTemplates());
    }

    if (action === "saveMailTemplates") {
      assertRoles(userCtx, ["admin"], "Admin login required.");
      return jsonResponse(await saveGreMailTemplates(
        actorEmail,
        requireString(payload.providerIntroTemplate),
        requireString(payload.curatorForwardTemplate),
        requireString(payload.solutionSeekerTemplate),
        requireString(payload.needSeekerTemplate),
        typeof payload.inboundAutoSyncEnabled === "boolean" ? payload.inboundAutoSyncEnabled : null,
        payload.lshContactEmails,
        payload.lshHelpCcEmails,
        requireString(payload.lshRequestSupportTemplate),
        requireString(payload.lshEmailProviderTemplate),
      ));
    }

    if (action === "updateUserRole") {
      assertRoles(userCtx, ["admin"], "Admin login required.");
      return jsonResponse(await updateUserRole(requireString(payload.userId), requireString(payload.role)));
    }

    if (action === "completeUserRoleActivation") {
      assertRoles(userCtx, ["admin"], "Admin login required.");
      return jsonResponse(await completeUserRoleActivation(requireString(payload.userId), requireString(payload.otp)));
    }

    if (action === "refreshUserDirectory") {
      assertRoles(userCtx, ["admin"], "Admin login required.");
      return jsonResponse(await refreshUserDirectory());
    }

    if (action === "removeManagedUser") {
      assertRoles(userCtx, ["admin"], "Admin login required.");
      return jsonResponse(await removeManagedUser(requireString(payload.userId), requireString(payload.removalMode) || "org_only"));
    }

    // userCtx has already validated the session above. Re-validating it here
    // doubled the database work and wrote the same last_used_at row again for
    // every admin snapshot request.
    assertRoles(userCtx, ["admin", "moderator"], "Admin or moderator login required.");
    const adminActorEmail = requireString(userCtx.user.email).toLowerCase();
    const adminActorRole = requireString(userCtx.user.role).toLowerCase();

    if (action === "adminSnapshot") {
      return jsonResponse(await getAdminSnapshot());
    }

    if (action === "adminUsersSnapshot") {
      return jsonResponse(await getAdminUsersSnapshot());
    }

    if (action === "adminMailImpactSnapshot") {
      return jsonResponse(await getAdminMailImpactSnapshot());
    }

    if (action === "adminDataSyncSnapshot") {
      return jsonResponse(await getAdminDataSyncSnapshot());
    }

    if (action === "adminApprovalsSnapshot") {
      return jsonResponse(await getAdminApprovalsSnapshot());
    }

    if (action === "adminAtlasSnapshot") {
      return jsonResponse(await getAdminAtlasSnapshot());
    }

    if (action === "reviewAtlasContribution") {
      assertRoles(userCtx, ["admin"], "Admin login required to review Atlas submissions.");
      const updateData = payload.update && typeof payload.update === "object"
        ? payload.update as Record<string, unknown>
        : {};
      return jsonResponse(await reviewAtlasContribution(
        requireString(payload.contributionId),
        requireString(payload.decision),
        updateData,
        requireString(payload.reviewNote),
        { id: requireString(userCtx.user.id), email: adminActorEmail },
      ));
    }

    if (action === "adminLocalSolutionsSnapshot") {
      return jsonResponse(await getAdminLocalSolutionsSnapshot());
    }

    if (action === "adminLocalNeedsSnapshot") {
      return jsonResponse(await getAdminLocalNeedsSnapshot());
    }

    if (action === "assignCurator") {
      return jsonResponse(await assignCurator(requireString(payload.needId), requireString(payload.curatorId) || null, adminActorEmail));
    }

    if (action === "approveNeed") {
      if (isModeratorMisRole(adminActorRole) && requireString(payload.decision).toLowerCase() === "reject") {
        throw new Error("Moderators cannot reject needs.");
      }
      return jsonResponse(await approveNeed(requireString(payload.needId), requireString(payload.decision), requireString(payload.reviewNotes), adminActorEmail));
    }

    if (action === "reviewUpdateRequest") {
      if (isModeratorMisRole(adminActorRole) && requireString(payload.decision).toLowerCase() === "reject") {
        throw new Error("Moderators cannot reject curator updates.");
      }
      return jsonResponse(await reviewUpdateRequest(requireString(payload.requestId), requireString(payload.decision), requireString(payload.reviewNotes), adminActorEmail));
    }

    if (action === "debugGreNeedSync") {
      return jsonResponse(await debugGreNeedSync(requireString(payload.needId)));
    }

    if (action === "reviewFormSubmission") {
      if (isModeratorMisRole(adminActorRole) && requireString(payload.decision).toLowerCase() === "reject") {
        throw new Error("Moderators cannot reject form submissions.");
      }
      const updateData = payload.update && typeof payload.update === "object" ? payload.update as Record<string, unknown> : null;
      if (updateData) {
        await updateFormSubmission(requireString(payload.submissionId), updateData, adminActorEmail);
      }
      return jsonResponse(await approveFormSubmission(
        requireString(payload.submissionId),
        requireString(payload.decision),
        requireString(payload.reviewNotes),
        adminActorEmail,
      ));
    }

    if (action === "updateFormSubmission") {
      return jsonResponse(await updateFormSubmission(
        requireString(payload.submissionId),
        (payload.update && typeof payload.update === "object") ? payload.update as Record<string, unknown> : {},
        adminActorEmail,
      ));
    }

    if (action === "updateLocalSolution") {
      return jsonResponse(await updateLocalSolution(
        requireString(payload.offeringId),
        (payload.payload && typeof payload.payload === "object") ? payload.payload as Record<string, unknown> : {},
        adminActorEmail,
      ));
    }

    if (action === "getLocalSolutionDetail") {
      return jsonResponse(await getLocalSolutionDetail(requireString(payload.offeringId)));
    }

    if (action === "deleteLocalSolution") {
      if (isModeratorMisRole(adminActorRole)) {
        throw new Error("Moderators cannot delete local solutions.");
      }
      return jsonResponse(await deleteLocalSolution(requireString(payload.offeringId)));
    }

    if (action === "updateLocalNeed") {
      return jsonResponse(await updateLocalNeed(
        requireString(payload.needId),
        (payload.payload && typeof payload.payload === "object") ? payload.payload as Record<string, unknown> : {},
      ));
    }

    if (action === "getLocalNeedDetail") {
      return jsonResponse(await getLocalNeedDetail(requireString(payload.needId)));
    }

    if (action === "deleteLocalNeed") {
      if (isModeratorMisRole(adminActorRole)) {
        throw new Error("Moderators cannot delete local needs.");
      }
      return jsonResponse(await deleteLocalNeed(requireString(payload.needId)));
    }

    if (action === "upsertOption") {
      return jsonResponse(await upsertOption(requireString(payload.optionType), requireString(payload.label)));
    }

    if (action === "importInboundWorkbook") {
      return jsonResponse(
        await importInboundWorkbook(payload.rows, requireString(payload.fileName) || "GRE inbound workbook", adminActorEmail, requireString(payload.aiProvider) || defaultAiProvider),
      );
    }

    if (action === "syncGreLiveInbounds") {
      return jsonResponse(await syncGreLiveInbounds(adminActorEmail, requireString(payload.aiProvider) || defaultAiProvider));
    }

    if (action === "syncGreChatbotData") {
      return jsonResponse(await syncGreChatbotData(requireString(payload.aiProvider) || defaultAiProvider));
    }

    if (action === "syncGreChatbotDataPage") {
      return jsonResponse(await syncGreChatbotDataPage(
        requireString(payload.aiProvider) || defaultAiProvider,
        payload.offset,
        payload.limit,
        payload.includeTraders,
      ));
    }

    if (action === "downloadGreChatbotReport") {
      return jsonResponse(await downloadGreChatbotReport(requireString(payload.reportKind)));
    }

    if (action === "downloadGreInboundReport") {
      return jsonResponse(await downloadGreInboundReport());
    }

    if (action === "uploadChatbotWorkbooks") {
      return jsonResponse(await uploadChatbotWorkbooks(
        requireString(payload.solutionBase64) || "",
        requireString(payload.traderBase64) || "",
        requireString(payload.solutionFileName) || "uploaded_solutions.xlsx",
        requireString(payload.traderFileName) || "uploaded_traders.xlsx",
        requireString(payload.aiProvider) || defaultAiProvider,
      ));
    }

    if (action === "uploadChatbotNormalized") {
      return jsonResponse(await uploadChatbotNormalized(
        Array.isArray(payload.traders) ? payload.traders as Record<string, unknown>[] : [],
        Array.isArray(payload.solutions) ? payload.solutions as Record<string, unknown>[] : [],
        Array.isArray(payload.offerings) ? payload.offerings as Record<string, unknown>[] : [],
        requireString(payload.solutionFileName) || "normalized_solutions.json",
        requireString(payload.traderFileName) || "normalized_traders.json",
        requireString(payload.aiProvider) || defaultAiProvider,
      ));
    }

      if (action === "refreshNeedIntelligence") {
        return jsonResponse(await refreshNeedIntelligence(adminActorEmail, requireString(payload.aiProvider) || defaultAiProvider));
      }

      if (action === "refreshChatbotIntelligence") {
        return jsonResponse(await refreshChatbotIntelligence(requireString(payload.aiProvider) || defaultAiProvider));
      }

      if (action === "generateNeedSuggestedQuestions") {
        return jsonResponse(await generateSuggestedQuestionsForNeed(requireString(payload.needId), adminActorEmail));
      }

      if (action === "rejectNeedSuggestedQuestions") {
        return jsonResponse(await rejectSuggestedQuestionsForNeed(requireString(payload.needId), adminActorEmail));
      }

      if (action === "saveNeedSuggestedQuestions") {
        return jsonResponse(await saveSuggestedQuestionsForNeed(
          requireString(payload.needId),
          payload.questions,
          adminActorEmail,
          requireString(payload.sourceLabel) || "manual",
        ));
      }

      if (action === "applyNeedOverride") {
        return jsonResponse(await applyNeedOverride(
          requireString(payload.needId),
          (payload.patch && typeof payload.patch === "object") ? payload.patch as Record<string, unknown> : {},
          requireString(payload.conflictNote),
          Boolean(payload.resolveConflict),
          adminActorEmail,
        ));
      }

      if (action === "resolveEditConflict") {
        if (isModeratorMisRole(adminActorRole) && requireString(payload.decision).toLowerCase() === "reject") {
          throw new Error("Moderators cannot reject edit conflicts.");
        }
        return jsonResponse(await resolveEditConflict(
          requireString(payload.submissionId),
          requireString(payload.decision),
          requireString(payload.reviewNotes),
          adminActorEmail,
        ));
      }

    // ===== GRE SOLUTION SYNC ACTIONS =====
    if (action === "probeGreTenantLogin") {
      return jsonResponse(await probeGreTenantLogin(payload, adminActorEmail));
    }

    if (action === "dryRunGreSolutionUpload") {
      return jsonResponse(await dryRunGreSolutionUpload(payload, adminActorEmail));
    }

    if (action === "uploadLocalSolutionToGre") {
      if (isModeratorMisRole(adminActorRole)) {
        throw new Error("Moderators cannot upload solutions to GRE.");
      }
      return jsonResponse(await uploadLocalSolutionToGre(payload, adminActorEmail));
    }

    if (action === "getGreSolutionLinkState") {
      return jsonResponse(await getGreSolutionLinkState(payload, adminActorEmail));
    }

    if (action === "resumeGreSolutionApproval") {
      if (isModeratorMisRole(adminActorRole)) {
        throw new Error("Moderators cannot reconcile GRE solution approvals.");
      }
      return jsonResponse(await resumeGreSolutionApproval(payload, adminActorEmail));
    }

    if (action === "getGreValueChains") {
      return jsonResponse(await getGreValueChains());
    }

    if (action === "getGreOfferingSubtypes") {
      return jsonResponse(await getGreOfferingSubtypes(payload));
    }

      return jsonResponse({ error: "Unsupported action." }, 400);
  } catch (error) {
    if (error instanceof GreTraderPasswordRequiredError) {
      return jsonResponse({
        error: error.message,
        code: error.code,
        traderId: error.traderId,
        tenantLogin: error.tenantLogin,
      }, 409);
    }
    const message = error instanceof Error ? error.message : "Function failed.";
    return jsonResponse({ error: message }, 400);
  }
});
