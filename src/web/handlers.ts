import type {
  Request,
  RequestParameters,
  ResponseTemplate,
  EventWithCalendarId,
  Report,
} from '../types';
import type { Capabilities } from '../capabilities';
import { validParams } from '../utils/validation';
import { jsonOut } from '../utils/formatting';
import { applyAction } from '../actions/utils';
import { findUrlAction, URL_ACTIONS } from '../actions/registry';
import { standardTemplate, responseStandard } from './templates';

export function responseInvalidParams(request: Request): GoogleAppsScript.HTML.HtmlOutput {
  let message = '<p>Missing parameters:</p>\n<ol>\n';
  if (!request.parameter.calendarId) {
    message += '<li>Missing calendarId.</li>\n';
  }
  if (!request.parameter.eventId) {
    message += '<li>Missing eventId.</li>\n';
  }
  if (!request.parameter.action) {
    message += '<li>Missing action.</li>\n';
  }
  message += '</ol>';
  const template = standardTemplate() as ResponseTemplate;
  template.status = 'error';
  template.message = message;
  template.detail = jsonOut(request);
  return responseStandard(template);
}

export function responseEventNotFound(request: Request): GoogleAppsScript.HTML.HtmlOutput {
  const template = standardTemplate() as ResponseTemplate;
  template.status = 'error';
  template.message = '<p>Event not found.</p>\n';
  template.detail = jsonOut(request);
  return responseStandard(template);
}

export function responseError(
  request: Request,
  event: EventWithCalendarId,
  err: unknown
): GoogleAppsScript.HTML.HtmlOutput {
  const template = standardTemplate() as ResponseTemplate;
  template.status = 'error';
  if (err instanceof Error) {
    template.message = '<p>' + err + '</p>\n';
  } else {
    template.message = '<p>Unknown error occurred.</p><code>' + JSON.stringify(err) + '</code>\n';
  }
  template.detail = jsonOut({ request, event, error: err });
  return responseStandard(template);
}

export function responseSuccess(report: Report): GoogleAppsScript.HTML.HtmlOutput {
  const event = report.event;
  const message =
    '<p><a target="_parent" href="' + event.htmlLink + '">Event</a> ' + report.message + '.</p>\n';
  const template = standardTemplate() as ResponseTemplate;
  template.status = 'success';
  template.message = message;
  template.detail = jsonOut(event);
  return responseStandard(template);
}

/**
 * Web App server. Handle GET requests (from links in generated emails).
 */
export function doGet(request: Request, caps: Capabilities): GoogleAppsScript.HTML.HtmlOutput {
  // Should really be a POST, but that's hard to do from an email
  const params: RequestParameters = request.parameter;

  if (!validParams(params)) {
    return responseInvalidParams(request);
  }

  const event = caps.calendar.get(params.calendarId, params.eventId);
  if (!event) {
    return responseEventNotFound(request);
  }

  try {
    console.log(`doGet: processing ${params.action} for event ${params.eventId}`);

    const urlAction = findUrlAction(params.action);
    if (!urlAction) {
      const known = URL_ACTIONS.map((action) => action.kind).join(', ');
      throw new Error(`Unknown action: ${params.action}. Links can apply: ${known}.`);
    }

    const result = applyAction(urlAction.action, event, caps);
    return responseSuccess({ event: result.updatedEvent, message: urlAction.doneMessage });
  } catch (err: unknown) {
    return responseError(request, event, err);
  }
}
