/**
 * `@reethikarr/outlook-followups`: scan recent Outlook mail (Microsoft Graph)
 * for messages you still owe a reply or a form to, so a workflow can alert you.
 *
 * Read-only: it never sends, moves, or marks mail. The Graph access token comes
 * from a vault via a CEL expression, so it is never stored in the definition.
 *
 * @module
 */

import { z } from "npm:zod@4.4.3";

/** One message as read from Microsoft Graph, trimmed to the fields the scan needs. */
export interface RawMessage {
  id: string;
  subject: string;
  bodyPreview: string;
  from: string;
  receivedDateTime: string;
  isRead: boolean;
  flagStatus: string;
}

/** Why a message needs a follow-up: a form to fill, a reply owed, or a flag you set. */
export type FollowUpKind = "form" | "reply" | "flagged";

/** A message you still owe an answer to, with its age in hours. */
export interface FollowUp {
  id: string;
  subject: string;
  from: string;
  kind: FollowUpKind;
  ageHours: number;
}

const FORM =
  /\b(fill (out|in)|complete (the|this|your)|submit|survey|questionnaire|form|rsvp|sign[- ]?up|sign (the|this))\b/i;
const REPLY =
  /\b(please (respond|reply|confirm|let me know)|respond by|reply by|can you|could you|action required|your response|awaiting your|need your)\b|\?\s*$/i;

/** Decide if one message needs follow-up. Form beats reply beats flagged. */
export function needsFollowUp(m: RawMessage, now: Date): FollowUp | null {
  const text = `${m.subject}\n${m.bodyPreview}`;
  let kind: FollowUpKind | null = null;
  if (FORM.test(text)) kind = "form";
  else if (REPLY.test(text)) kind = "reply";
  else if (m.flagStatus === "flagged") kind = "flagged";
  if (!kind) return null;
  const ageHours = Math.round(
    (now.getTime() - Date.parse(m.receivedDateTime)) / 3_600_000,
  );
  return { id: m.id, subject: m.subject, from: m.from, kind, ageHours };
}

interface GraphMessage {
  id: string;
  subject?: string;
  bodyPreview?: string;
  receivedDateTime: string;
  isRead: boolean;
  flag?: { flagStatus?: string };
  from?: { emailAddress?: { address?: string } };
}

const MAX_PAGES = 5;
const SCOPE = "https://graph.microsoft.com/Mail.Read offline_access";

/** Form body for the device-code poll request. */
export function pollBody(clientId: string, deviceCode: string): string {
  return new URLSearchParams({
    grant_type: "urn:ietf:params:oauth:grant-type:device_code",
    client_id: clientId,
    device_code: deviceCode,
  }).toString();
}

/** What the poll answered: still waiting, a token, or a hard failure. */
export function readPoll(
  status: number,
  body: { access_token?: string; error?: string },
): "wait" | "done" | "fail" {
  if (status === 200 && body.access_token) return "done";
  if (body.error === "authorization_pending" || body.error === "slow_down") {
    return "wait";
  }
  return "fail";
}

/** fetch that retries 429 and 503 with a growing pause; other statuses return at once. */
export async function fetchRetry(
  fetchFn: (u: string, i?: RequestInit) => Promise<Response>,
  url: string,
  init: RequestInit,
  tries = 3,
  sleep: (ms: number) => Promise<void> = (ms) =>
    new Promise((r) => setTimeout(r, ms)),
): Promise<Response> {
  let res = await fetchFn(url, init);
  for (
    let n = 1;
    n < tries && (res.status === 429 || res.status === 503);
    n++
  ) {
    await sleep(1000 * 2 ** n);
    res = await fetchFn(url, init);
  }
  return res;
}

type Context = {
  globalArgs: { token: string; clientId: string; tenant: string };
  logger: { info: (msg: string) => void };
  writeResource: (
    spec: string,
    name: string,
    data: Record<string, unknown>,
  ) => Promise<unknown>;
};

/** The model definition: `signIn` for device-code login and `scan` for the inbox read. */
export const model = {
  type: "@reethikarr/outlook-followups",
  version: "2026.12.28.2",
  globalArguments: z.object({
    clientId: z.string().describe(
      "Entra app (public client) id with delegated Mail.Read",
    ),
    tenant: z.string().default("organizations"),
    token: z.string().meta({ sensitive: true }).describe(
      "Microsoft Graph access token with Mail.Read, from a vault",
    ),
  }),
  resources: {
    session: {
      description: "Graph access token from the last sign-in",
      schema: z.object({
        accessToken: z.string().meta({ sensitive: true }),
        signedInAt: z.string(),
      }),
      lifetime: "1d",
      garbageCollection: 3,
    },
    followups: {
      description: "Mail that still needs a reply or a form",
      schema: z.object({
        count: z.number(),
        items: z.array(z.object({
          id: z.string(),
          subject: z.string(),
          from: z.string(),
          kind: z.enum(["form", "reply", "flagged"]),
          ageHours: z.number(),
        })),
        checkedAt: z.string(),
      }),
      lifetime: "7d",
      garbageCollection: 10,
    },
  },
  methods: {
    signIn: {
      description:
        "Device-code sign-in: prints a code to enter at the Microsoft login page, then stores the access token",
      arguments: z.object({}),
      execute: async (_a: Record<string, never>, ctx: Context) => {
        const base =
          `https://login.microsoftonline.com/${ctx.globalArgs.tenant}/oauth2/v2.0`;
        const start = await fetch(`${base}/devicecode`, {
          method: "POST",
          headers: { "Content-Type": "application/x-www-form-urlencoded" },
          body: new URLSearchParams({
            client_id: ctx.globalArgs.clientId,
            scope: SCOPE,
          }),
        });
        if (!start.ok) throw new Error(`Device code answered ${start.status}`);
        const d = await start.json() as {
          device_code: string;
          user_code: string;
          verification_uri: string;
          interval: number;
          expires_in: number;
        };
        ctx.logger.info(`Open ${d.verification_uri} and enter ${d.user_code}`);
        const deadline = Date.now() + d.expires_in * 1000;
        let interval = d.interval;
        while (Date.now() < deadline) {
          await new Promise((r) => setTimeout(r, interval * 1000));
          const res = await fetch(`${base}/token`, {
            method: "POST",
            headers: { "Content-Type": "application/x-www-form-urlencoded" },
            body: pollBody(ctx.globalArgs.clientId, d.device_code),
          });
          const body = await res.json();
          const state = readPoll(res.status, body);
          if (state === "wait") {
            if (body.error === "slow_down") interval += 5;
            continue;
          }
          if (state === "fail") {
            throw new Error(`Sign-in failed: ${body.error}`);
          }
          const handle = await ctx.writeResource("session", "graph", {
            accessToken: body.access_token,
            signedInAt: new Date().toISOString(),
          });
          return { dataHandles: [handle] };
        }
        throw new Error("Sign-in timed out");
      },
    },
    scan: {
      description:
        "Read recent inbox mail and list messages that need a reply or form",
      arguments: z.object({
        daysBack: z.number().int().min(1).max(30).default(7),
      }),
      execute: async (args: { daysBack: number }, ctx: Context) => {
        const now = new Date();
        const since = new Date(now.getTime() - args.daysBack * 86_400_000)
          .toISOString();
        const url =
          "https://graph.microsoft.com/v1.0/me/mailFolders/inbox/messages" +
          `?$top=100&$orderby=receivedDateTime desc` +
          `&$filter=${encodeURIComponent(`receivedDateTime ge ${since}`)}` +
          "&$select=id,subject,bodyPreview,receivedDateTime,isRead,flag,from";
        ctx.logger.info(
          `Scanning the inbox for the last ${args.daysBack} days`,
        );
        const value: GraphMessage[] = [];
        let next: string | undefined = url;
        for (let page = 0; next && page < MAX_PAGES; page++) {
          const res = await fetchRetry(fetch, next, {
            headers: { Authorization: `Bearer ${ctx.globalArgs.token}` },
          });
          if (!res.ok) {
            const detail = (await res.text()).slice(0, 200);
            throw new Error(
              `Graph inbox read answered ${res.status}: ${detail}`,
            );
          }
          const body = await res.json() as {
            value: GraphMessage[];
            "@odata.nextLink"?: string;
          };
          value.push(...body.value);
          next = body["@odata.nextLink"];
        }
        const items = value
          .map((g) =>
            needsFollowUp({
              id: g.id,
              subject: g.subject ?? "",
              bodyPreview: g.bodyPreview ?? "",
              from: g.from?.emailAddress?.address ?? "",
              receivedDateTime: g.receivedDateTime,
              isRead: g.isRead,
              flagStatus: g.flag?.flagStatus ?? "notFlagged",
            }, now)
          )
          .filter((x): x is FollowUp => x !== null);
        const handle = await ctx.writeResource("followups", "inbox", {
          count: items.length,
          items,
          checkedAt: now.toISOString(),
        });
        ctx.logger.info(`Found ${items.length} messages needing follow-up`);
        return { dataHandles: [handle] };
      },
    },
  },
};
