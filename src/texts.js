// Every word a person reads in our own windows. The words of Outlook's window are in
// manifests/manifest.xml; tests/published.test.mjs checks that both say the same.

/** @typedef {typeof TEXTS.en} Words */

export const TEXTS = {
  en: {
    title: "Report this email to ZENDATA",
    intro: "We check it and answer you by email.",
    clicked: "I clicked, opened a file or replied",
    comment: "Comment (optional)",
    send: "Report",
    sending: "Sending...",
    thanks: "Thank you",
    done: "Your report is on its way to ZENDATA. We answer you by email.",
    doneClicked:
      "You did the right thing. Please call us now: {phone}. If you gave a password, change it now.",
    canDelete: "You can now delete the email.",
    failedTitle: "Not sent",
    failed:
      "Your report was not sent. Try again, or forward the email as an attachment to support@zendata.security.",
    failedClicked: "Please call us now: {phone}.",
    again: "Try again",
    help: "What happens next",
  },
  fr: {
    title: "Signaler ce courriel à ZENDATA",
    intro: "Nous le contrôlons et vous répondons par courriel.",
    clicked: "J'ai cliqué, ouvert un fichier ou répondu",
    comment: "Commentaire (facultatif)",
    send: "Signaler",
    sending: "Envoi en cours...",
    thanks: "Merci",
    done: "Votre signalement est en route vers ZENDATA. Nous vous répondons par courriel.",
    doneClicked:
      "Vous avez bien fait de nous le dire. Appelez-nous tout de suite : {phone}. Si vous avez donné un mot de passe, changez-le maintenant.",
    canDelete: "Vous pouvez maintenant supprimer le courriel.",
    failedTitle: "Non envoyé",
    failed:
      "Votre signalement n'est pas parti. Réessayez, ou transférez le courriel en pièce jointe à support@zendata.security.",
    failedClicked: "Appelez-nous tout de suite : {phone}.",
    again: "Réessayer",
    help: "Ce qui se passe ensuite",
  },
};

/** Our number for the region of the person's Outlook. Windows names of the time zones. */
const PHONES = {
  "Arabian Standard Time": "800 0120009", // United Arab Emirates
  "Arab Standard Time": "+973 6500 2035", // Bahrain, Saudi Arabia, Kuwait, Qatar
  "Singapore Standard Time": "+65 3105 8780",
};
export const PHONE_DEFAULT = "+41 22 588 65 90"; // Switzerland

/** @param {string | undefined} timeZone */
export function phoneFor(timeZone) {
  const zones = /** @type {Record<string, string>} */ (PHONES);
  return (timeZone && zones[timeZone]) || PHONE_DEFAULT;
}

/** French for every French Outlook, English for all others. @param {string | undefined} locale */
export function isFrench(locale) {
  return /^fr\b/i.test(locale || "");
}

/**
 * What the person reads after "Report".
 * @param {Words} words @param {{ sent: boolean, clicked: boolean, phone: string }} result
 */
export function closingWords(words, { sent, clicked, phone }) {
  if (sent) return { title: words.thanks, text: clicked ? words.doneClicked.replace("{phone}", phone) : words.done };
  const call = clicked ? " " + words.failedClicked.replace("{phone}", phone) : "";
  return { title: words.failedTitle, text: words.failed + call };
}
