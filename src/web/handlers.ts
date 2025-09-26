import type {
  Request,
  RequestParameters,
  ResponseTemplate,
  EventWithCalendarId,
  Report,
  Action,
} from '../types';
import { validParams } from '../utils/validation';
import { jsonOut } from '../utils/formatting';
import { getCalendarEvent } from '../calendar/events';
import { makeEventBe } from '../rules/actions';
import { createSimpleAction, applyAction } from '../actions/utils';
import { ActionType, ACTION_TYPE, ActionSchema } from '../actions/registry';
import { standardTemplate, responseStandard } from './templates';

/**
 * Check if an action is handled by the new registry system
 */
function isRegistryAction(action: string): action is ActionType {
  return Object.values(ACTION_TYPE).includes(action as ActionType);
}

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
export function doGet(request: Request): GoogleAppsScript.HTML.HtmlOutput {
  // Should really be a POST, but that's hard to do from an email
  const params: RequestParameters = request.parameter;

  if (!validParams(params)) {
    return responseInvalidParams(request);
  }

  const event = getCalendarEvent(params.calendarId, params.eventId);
  if (!event) {
    return responseEventNotFound(request);
  }

  try {
    Logger.log(`doGet: processing ${params.action} for event ${params.eventId}`);

    // Use new action system for registry-based actions
    if (isRegistryAction(params.action)) {
      // Validate the action invocation
      const parseResult = ActionSchema.safeParse(params.action);
      if (parseResult.success) {
        const action = createSimpleAction(params.action as ActionType);
        const result = applyAction(action, event);
        const report = { event: result.event, message: action.eventLogTemplate(result.event) };
        return responseSuccess(report);
      } else {
        throw new Error(`Invalid action invocation: ${params.action}`);
      }
    }

    // Fallback to old system for backward compatibility
    const report = makeEventBe(params.action as Action, event);
    return responseSuccess(report);
  } catch (err: unknown) {
    return responseError(request, event, err);
  }
}
