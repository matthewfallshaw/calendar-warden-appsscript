const SOURCE_REPOSITORY_URL = 'https://github.com/matthewfallshaw/calendar-warden-appsscript';

/** The Apps Script project this code is running in. */
export function scriptProjectUrl(): string {
  return `https://script.google.com/d/${ScriptApp.getScriptId()}/edit`;
}

/** Identifies the sender of an email: which bot, its source, and where it runs. */
export function emailSignature(): string {
  return (
    '\n\n<hr><p style="color: #666; font-size: smaller;">' +
    'Sent by <strong>CalendarWarden</strong>. ' +
    `Source: <a href="${SOURCE_REPOSITORY_URL}">${SOURCE_REPOSITORY_URL}</a>. ` +
    `Runs in Apps Script project <a href="${scriptProjectUrl()}">${scriptProjectUrl()}</a>.` +
    '</p>'
  );
}
