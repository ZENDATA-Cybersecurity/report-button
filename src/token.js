// Sign-in through Outlook itself (nested app authentication). Tokens stay in memory only.
import { createNestablePublicClientApplication } from "@azure/msal-browser";
import config from "../config.json" with { type: "json" };
import { ReportError } from "./report.js";

/** @type {ReturnType<typeof createNestablePublicClientApplication> | undefined} */
let application;

function signIn() {
  if (!application) {
    application = createNestablePublicClientApplication({
      auth: { clientId: config.clientId, authority: "https://login.microsoftonline.com/common" },
      cache: { cacheLocation: "memoryStorage" },
    });
  }
  return application;
}

/** Microsoft's short code for the reason, for example "consent_required". @param {unknown} error */
const codeOf = (error) => String((error && /** @type {{ errorCode?: string }} */ (error).errorCode) || "unknown");

/**
 * @param {string[]} scopes
 * @param {boolean} mayAsk  Outlook's report window cannot open a sign-in window, our panel can.
 */
export async function getToken(scopes, mayAsk) {
  try {
    const app = await signIn();
    try {
      return (await app.acquireTokenSilent({ scopes })).accessToken;
    } catch (error) {
      if (!mayAsk) throw error;
      return (await app.acquireTokenPopup({ scopes })).accessToken;
    }
  } catch (error) {
    throw new ReportError("signin", codeOf(error));
  }
}
