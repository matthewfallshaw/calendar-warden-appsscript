import { emailSignature } from './signature';

/** Send an HTML email, signed (see emailSignature). */
export function sendEmail(body: string, headers: { [key: string]: string }): void {
  const msg = Gmail!.newMessage();
  const raw =
    Object.keys(headers).reduce((acc, k, ii) => {
      const v = headers[k];
      const e = k + ': ' + v;
      return ii === 0 ? e : acc + '\r\n' + e;
    }, '') +
    '\r\n\r\n' +
    body +
    emailSignature();
  msg.raw = Utilities.base64EncodeWebSafe(raw);
  const gu = Gmail!.Users as GoogleAppsScript.Gmail.Collection.UsersCollection;
  const gm = gu.Messages as GoogleAppsScript.Gmail.Collection.Users.MessagesCollection;
  gm.send(msg, 'me');
}
