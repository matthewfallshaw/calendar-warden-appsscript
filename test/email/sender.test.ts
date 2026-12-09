import { describe, it, expect, vi, beforeEach } from 'vitest';
import { sendEmail } from '../../src/email/sender';

describe('sendEmail', () => {
  const sent: string[] = [];

  beforeEach(() => {
    sent.length = 0;
    global.Gmail = {
      newMessage: () => ({}),
      Users: { Messages: { send: vi.fn((message: { raw: string }) => sent.push(message.raw)) } },
    } as unknown as GoogleAppsScript.Gmail;
    global.Utilities = {
      base64EncodeWebSafe: (text: string) => text,
    } as unknown as GoogleAppsScript.Utilities.Utilities;
    global.ScriptApp = {
      getScriptId: () => 'SCRIPT123',
    } as unknown as GoogleAppsScript.Script.ScriptApp;
  });

  it('signs every email: who sent it, its source, and the project it runs in', () => {
    sendEmail('<p>Body</p>', { Subject: 'Hi' });

    expect(sent).toHaveLength(1);
    const [, body] = sent[0].split('\r\n\r\n');
    expect(body.startsWith('<p>Body</p>')).toBe(true);
    expect(body).toContain('CalendarWarden');
    expect(body).toContain('https://github.com/matthewfallshaw/calendar-warden-appsscript');
    expect(body).toContain('https://script.google.com/d/SCRIPT123/edit');
  });
});
