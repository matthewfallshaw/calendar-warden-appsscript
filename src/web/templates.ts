import { googleCalendarFavicon } from '../utils/formatting';

export function standardTemplate(): GoogleAppsScript.HTML.HtmlTemplate {
  const template = HtmlService.createTemplateFromFile('Index');
  return template;
}

export function responseStandard(
  template: GoogleAppsScript.HTML.HtmlTemplate
): GoogleAppsScript.HTML.HtmlOutput {
  const output = template.evaluate();
  output.setTitle('Calendar Warden');
  output.addMetaTag('viewport', 'width=device-width, initial-scale=1');
  output.setFaviconUrl(googleCalendarFavicon());
  return output;
}

export function include(filename: string) {
  // called from Index.html
  const content = HtmlService.createHtmlOutputFromFile(filename).getContent();
  return content;
}

export function getScriptUrl() {
  var scriptId = ScriptApp.getScriptId();
  return 'https://script.google.com/d/' + scriptId + '/edit';
}
