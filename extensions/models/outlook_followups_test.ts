import { assertEquals } from "jsr:@std/assert@1";
import {
  fetchRetry,
  needsFollowUp,
  pollBody,
  type RawMessage,
  readPoll,
} from "./outlook_followups.ts";

const now = new Date("2026-12-28T12:00:00Z");

function msg(over: Partial<RawMessage>): RawMessage {
  return {
    id: "1",
    subject: "Hello",
    bodyPreview: "just fyi",
    from: "a@example.org",
    receivedDateTime: "2026-12-28T08:00:00Z",
    isRead: true,
    flagStatus: "notFlagged",
    ...over,
  };
}

Deno.test("plain read FYI mail needs nothing", () => {
  assertEquals(needsFollowUp(msg({}), now), null);
});

Deno.test("a form request is flagged as a form", () => {
  const r = needsFollowUp(
    msg({ subject: "Please fill out the annual survey form" }),
    now,
  );
  assertEquals(r?.kind, "form");
});

Deno.test("a question to reply to is flagged as reply", () => {
  const r = needsFollowUp(
    msg({ bodyPreview: "Could you please respond by Friday?" }),
    now,
  );
  assertEquals(r?.kind, "reply");
});

Deno.test("an Outlook-flagged message is flagged even without keywords", () => {
  const r = needsFollowUp(msg({ flagStatus: "flagged" }), now);
  assertEquals(r?.kind, "flagged");
});

Deno.test("age in hours is reported", () => {
  const r = needsFollowUp(msg({ flagStatus: "flagged" }), now);
  assertEquals(r?.ageHours, 4);
});

Deno.test("form wins over reply when both match", () => {
  const r = needsFollowUp(
    msg({ subject: "Action required: please respond via this form" }),
    now,
  );
  assertEquals(r?.kind, "form");
});

Deno.test("readPoll waits while the user has not signed in yet", () => {
  assertEquals(readPoll(400, { error: "authorization_pending" }), "wait");
});

Deno.test("readPoll is done when a token arrives", () => {
  assertEquals(readPoll(200, { access_token: "x" }), "done");
});

Deno.test("readPoll fails on a declined sign-in", () => {
  assertEquals(readPoll(400, { error: "authorization_declined" }), "fail");
});

Deno.test("pollBody names the device-code grant", () => {
  assertEquals(
    pollBody("cid", "dc").includes("grant_type=urn%3Aietf%3Aparams%3Aoauth"),
    true,
  );
});

function fakeFetch(statuses: number[]) {
  let i = 0;
  const calls: number[] = [];
  const fn = (_u: string) => {
    const s = statuses[Math.min(i++, statuses.length - 1)];
    calls.push(s);
    return Promise.resolve(new Response("x", { status: s }));
  };
  return { fn, calls };
}

Deno.test("fetchRetry retries a 429 then returns the success", async () => {
  const f = fakeFetch([429, 200]);
  const res = await fetchRetry(f.fn, "u", {}, 3, () => Promise.resolve());
  assertEquals(res.status, 200);
  assertEquals(f.calls, [429, 200]);
});

Deno.test("fetchRetry gives up after the last try and returns the 503", async () => {
  const f = fakeFetch([503]);
  const res = await fetchRetry(f.fn, "u", {}, 3, () => Promise.resolve());
  assertEquals(res.status, 503);
  assertEquals(f.calls.length, 3);
});

Deno.test("fetchRetry does not retry a 403", async () => {
  const f = fakeFetch([403, 200]);
  const res = await fetchRetry(f.fn, "u", {}, 3, () => Promise.resolve());
  assertEquals(res.status, 403);
  assertEquals(f.calls.length, 1);
});
