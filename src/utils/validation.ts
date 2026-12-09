import type { RequestParameters } from '../types';

export function validParams(params: RequestParameters): boolean {
  return (params.calendarId && params.eventId && params.action && true) || false;
}
