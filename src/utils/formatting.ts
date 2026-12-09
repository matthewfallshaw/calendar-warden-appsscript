export function jsonOut(json: object): string {
  return JSON.stringify(json, null, 2);
}

export function googleCalendarFavicon(): string {
  const baseUrl = 'https://calendar.google.com/googlecalendar/images/favicon_v2014_';
  return baseUrl + new Date().getDate() + '.ico';
}
