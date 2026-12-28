# @reethikarr/outlook-followups

Flag Outlook mail you still owe a reply or a form to. Read-only
(`Mail.Read`); no mail is sent, moved, or marked.

## Methods

- `signIn`: device-code sign-in. Prints a code to enter at the Microsoft
  login page, then stores the access token as a sensitive resource.
- `scan`: reads the inbox for the last `daysBack` days (1-30, default 7) and
  lists messages that look like a reply request, a form or survey, an RSVP,
  or that you flagged.

## Setup

1. Register an Entra app as a public client with delegated `Mail.Read` and
   device-code flow enabled.
2. Create a behavior with `clientId` and (optionally) `tenant`.
3. Run `signIn`, then pass the token to `scan` through a vault expression.

## Limits

- Detection is keyword-based on subject and preview; expect some misses and
  false positives.
- Reads at most 5 pages of results per scan.
- Retries Graph 429 and 503 up to 3 times.

## Example

Sign in once, then scan the last three days:

```bash
swamp model method run outlook signIn
swamp model method run outlook scan --input daysBack=3
```

The scan prints one line per message with its kind (`reply`, `form` or
`flagged`) and its age in hours. Nothing is sent, moved or marked.

## Keep the token out of the definition

The sign-in stores the access token as a sensitive resource, so the model
definition holds no secret:

```yaml
type: "@reethikarr/outlook-followups"
name: outlook
globalArguments: {}
```
