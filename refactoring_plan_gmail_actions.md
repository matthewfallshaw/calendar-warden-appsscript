### 8.3 Gmail Action Requests (Future Enhancement)

Using [Gmail Action Requests](https://developers.google.com/workspace/gmail/markup/actions/handling-action-requests) enables interactive buttons directly within Gmail that trigger server-side operations without opening a new page.

**Benefits**:

- **Better UX**: Actions execute in Gmail without opening a new page
- **More secure**: Google validates requests with Limited-Use Access Tokens and Bearer Tokens
- **Faster workflow**: One-click actions with inline feedback

**Implementation**:

1. **Email Markup**: Add JSON-LD schema to notification emails

   ```html
   <script type="application/ld+json">
     {
       "@context": "http://schema.org",
       "@type": "EmailMessage",
       "potentialAction": [
         {
           "@type": "HttpActionHandler",
           "name": "Make Free",
           "handler": {
             "@type": "HttpActionHandler",
             "url": "https://script.google.com/...?calendarId={{calendarId}}&eventId={{eventId}}&action=makeFree"
           }
         },
         {
           "@type": "HttpActionHandler",
           "name": "Make Busy",
           "handler": {
             "@type": "HttpActionHandler",
             "url": "https://script.google.com/...?calendarId={{calendarId}}&eventId={{eventId}}&action=makeBusy"
           }
         }
       ]
     }
   </script>
   ```

2. **Security Verification** (in `doPost` handler):
   - Verify User-Agent: `"Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/1.0 (KHTML, like Gecko; Gmail Actions)"`
   - Validate Limited-Use Access Token from request headers
   - Verify Bearer Token to confirm request originates from Google
   - Implement replay attack prevention

3. **Request Handler**: Implement `doPost` to handle action requests

   ```ts
   export function doPost(request: Request): GoogleAppsScript.Content.TextOutput {
     // 1. Verify the request is from Google
     if (!verifyGmailActionRequest(request)) {
       return ContentService.createTextOutput('Unauthorized').setMimeType(
         ContentService.MimeType.TEXT
       );
     }

     // 2. Parse action parameters from URL query string and request body
     const params = parseActionParams(request);

     // 3. Execute action via Runner
     const result = executeAction(params);

     // 4. Return appropriate HTTP status code:
     //    - 200: Success
     //    - 400/401/404: Permanent failure (user notified)
     //    - 408: Temporary failure (Google will retry)
     return ContentService.createTextOutput(JSON.stringify(result)).setMimeType(
       ContentService.MimeType.JSON
     );
   }
   ```

4. **Response Codes**:
   - `200 OK`: Action completed successfully
   - `400/401/404`: Permanent failure (Google tells user action failed)
   - `408`: Temporary failure (Google retries the request)

**Notes**:

- Gmail Actions may require registration/approval with Google for external use
- Google Apps Script web apps may have limitations on custom authentication headers
- Can be implemented after core refactoring is complete

---
