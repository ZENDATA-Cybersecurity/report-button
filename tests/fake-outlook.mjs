// A pretend Outlook, Microsoft Graph and sign-in, for the real built files.
// The runtime is as poor as classic Outlook's on Windows: no document, no storage, no full cryptography.
import { readFileSync } from "node:fs";
import vm from "node:vm";

export const EML =
  "From: Bad Actor <billing@evil.example>\r\nTo: anna@customer.example\r\nSubject: Invoice 123\r\n" +
  "Message-ID: <abc.123@evil.example>\r\nContent-Type: text/plain; charset=iso-8859-1\r\n\r\n" +
  "Pay here: https://evil.example/pay \xe9\xe8 \u0000\xff\r\n";
export const EML_BASE64 = Buffer.from(EML, "latin1").toString("base64");

const part = (/** @type {object} */ value) => Buffer.from(JSON.stringify(value)).toString("base64url");
const ID_TOKEN = [
  part({ alg: "RS256", typ: "JWT" }),
  part({ oid: "oid-1", tid: "tid-1", sub: "s", name: "Anna", preferred_username: "anna@customer.example", iss: "https://login.microsoftonline.com/tid-1/v2.0", aud: "x", exp: 4102444800, ver: "2.0" }),
  "signature",
].join(".");
const ACCOUNT = { homeAccountId: "oid-1.tid-1", environment: "login.microsoftonline.com", tenantId: "tid-1" };

/** Outlook's own sign-in. `answer` decides what a token request gets. */
export function bridge(answer = () => ({})) {
  /** @type {((text: string) => void)[]} */
  const listeners = [];
  /** @type {any[]} */
  const asked = [];
  return {
    asked,
    addEventListener: (/** @type {string} */ _type, /** @type {any} */ listener) => listeners.push(listener),
    postMessage: (/** @type {string} */ text) => {
      const request = JSON.parse(text);
      asked.push(request);
      let reply = { messageType: "NestedAppAuthResponse", requestId: request.requestId, success: true };
      if (request.method === "GetInitContext") {
        Object.assign(reply, { initContext: { sdkName: "office", sdkVersion: "1", accountContext: ACCOUNT, capabilities: {} } });
      } else {
        Object.assign(reply, {
          token: { access_token: "TOKEN-FOR-" + request.tokenParams.scope, id_token: ID_TOKEN, scope: request.tokenParams.scope, expires_in: 3600, authority: "https://login.microsoftonline.com/common" },
          account: { ...ACCOUNT, username: "anna@customer.example", localAccountId: "oid-1", name: "Anna" },
        }, answer(request));
      }
      setTimeout(() => listeners.forEach((listener) => listener(JSON.stringify(reply))), 0);
    },
  };
}
export const REFUSED = { success: false, token: undefined, account: undefined, error: { status: "USER_INTERACTION_REQUIRED", code: "consent_required", description: "SECRET-DETAIL" } };

/** @param {object} [change] */
export function office({ language = "en-US", zone = "W. Europe Standard Time", item = {}, original = EML_BASE64, host = "Outlook" } = {}) {
  /** @type {Record<string, Function>} */
  const actions = {};
  return {
    actions: { associate: (/** @type {string} */ name, /** @type {Function} */ run) => { actions[name] = run; } },
    associated: actions,
    onReady: () => Promise.resolve({ host: "Outlook", platform: "PC" }),
    AsyncResultStatus: { Succeeded: "succeeded", Failed: "failed" },
    HostType: { Outlook: "Outlook" },
    context: {
      displayLanguage: language,
      mailbox: {
        diagnostics: { hostName: host, hostVersion: "16.0.18025.20000" },
        userProfile: { timeZone: zone, emailAddress: "anna@customer.example", displayName: "Anna" },
        convertToRestId: (/** @type {string} */ id) => id.replace(/\//g, "-").replace(/\+/g, "_"),
        item: {
          itemId: "AAMk/Id+1=",
          subject: "Invoice 123",
          from: { displayName: "Bad Actor", emailAddress: "billing@evil.example" },
          internetMessageId: "<abc.123@evil.example>",
          dateTimeCreated: new Date("2026-12-27T17:39:00Z"),
          getAsFileAsync: (/** @type {any} */ _options, /** @type {Function} */ done) =>
            setTimeout(() => done(original ? { status: "succeeded", value: original } : { status: "failed", error: { code: 9018, message: "SECRET-DETAIL" } }), 0),
          ...item,
        },
      },
    },
  };
}

/**
 * Presses "Report" in a runtime without a page and returns what happened.
 * @param {{ options?: boolean[], freeText?: string, office?: any, answers?: any[], signIn?: any, clock?: number }} input
 */
export async function pressReport({ options = [false], freeText = "", office: outlook = office(), answers = [202], signIn, clock = 1 }) {
  /** @type {{ url: string, request: any }[]} */
  const sent = [];
  /** @type {string[]} */
  const log = [];
  const say = (/** @type {any[]} */ ...words) => log.push(words.join(" "));
  const nestedAppAuthBridge = bridge(signIn);
  const queue = [...answers];
  const context = vm.createContext({});
  const runtime = vm.runInContext("globalThis", context);
  Object.assign(runtime, {
    window: runtime, self: runtime, Office: outlook, nestedAppAuthBridge,
    console: { log: say, info: say, warn: say, error: say, debug: say },
    setTimeout: (/** @type {any} */ run, /** @type {number} */ ms) => setTimeout(run, ms / clock), clearTimeout, setInterval, clearInterval,
    crypto: { getRandomValues: (/** @type {any} */ array) => crypto.getRandomValues(array) },
    TextEncoder, TextDecoder, URL, URLSearchParams, btoa, atob,
    fetch: async (/** @type {string} */ url, /** @type {any} */ request) => {
      sent.push({ url, request });
      const answer = queue.length > 1 ? queue.shift() : queue[0];
      if (answer === "offline") throw new TypeError("Failed to fetch");
      if (answer === "silent") return new Promise(() => {});
      return new Response(answer === 202 ? null : "SECRET-DETAIL", { status: answer });
    },
  });
  vm.runInContext(readFileSync(new URL("../dist/report-button/event.js", import.meta.url), "utf8"), context);
  const completed = await new Promise((resolve) => outlook.associated.onReport({ options, freeText, completed: resolve }));
  return {
    completed: JSON.parse(JSON.stringify(completed)),
    sent: sent.map(({ url, request }) => ({ url, method: request.method, headers: request.headers, body: request.body && JSON.parse(request.body) })),
    log: log.join("\n"),
    asked: nestedAppAuthBridge.asked,
  };
}
