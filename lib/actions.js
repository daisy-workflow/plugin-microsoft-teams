// One handler per `operation` value the manifest declares. Each
// handler takes the resolved auth + the node inputs + the ctx signal,
// and returns the operation-specific payload that index.js wraps into
// the standard { ok, operation, status, result, url } envelope.

import { graphFetch, buildMessageBody, buildListQuery } from "./client.js";

// ── team.list ──────────────────────────────────────────────────────────
// Lists every team the registered app has access to. With application
// permissions, this is governed by Team.ReadBasic.All.
export async function teamList(auth, input, signal) {
  const { top = 20, filter, timeoutMs = 20000 } = input || {};
  const { status, body } = await graphFetch(
    auth,
    `/teams${buildListQuery({ top, filter })}`,
    { method: "GET" }, timeoutMs, signal,
  );
  return {
    status,
    result: { teams: body?.value || [], nextLink: body?.["@odata.nextLink"] || null },
    url:    null,
  };
}

// ── channel.list ───────────────────────────────────────────────────────
export async function channelList(auth, input, signal) {
  const { teamId, top = 20, filter, timeoutMs = 20000 } = input || {};
  if (!teamId) throw new Error("operation=channel.list requires teamId");

  const { status, body } = await graphFetch(
    auth,
    `/teams/${encodeURIComponent(teamId)}/channels${buildListQuery({ top, filter })}`,
    { method: "GET" }, timeoutMs, signal,
  );
  return {
    status,
    result: { channels: body?.value || [], nextLink: body?.["@odata.nextLink"] || null },
    url:    null,
  };
}

// ── channel.create ─────────────────────────────────────────────────────
export async function channelCreate(auth, input, signal) {
  const {
    teamId, displayName, description, membershipType = "standard",
    timeoutMs = 20000,
  } = input || {};
  if (!teamId)      throw new Error("operation=channel.create requires teamId");
  if (!displayName) throw new Error("operation=channel.create requires displayName");

  const reqBody = { displayName, membershipType };
  if (description) reqBody.description = description;

  const { status, body } = await graphFetch(
    auth,
    `/teams/${encodeURIComponent(teamId)}/channels`,
    { method: "POST", body: JSON.stringify(reqBody) },
    timeoutMs, signal,
  );
  return {
    status,
    result: body,
    url:    body?.webUrl || null,
  };
}

// ── channel.message.send ───────────────────────────────────────────────
// Note: post-message-as-app requires either RSC (resource-specific
// consent via a Teams app manifest) or the protected API approval flow
// from Microsoft. With application permissions on a freshly registered
// app this WILL return a 403 until that's set up. See README for the
// walk-through.
export async function channelMessageSend(auth, input, signal) {
  const {
    teamId, channelId,
    message, contentType, subject, importance,
    timeoutMs = 20000,
  } = input || {};
  if (!teamId)    throw new Error("operation=channel.message.send requires teamId");
  if (!channelId) throw new Error("operation=channel.message.send requires channelId");

  const reqBody = buildMessageBody({ message, contentType, subject, importance });
  const { status, body } = await graphFetch(
    auth,
    `/teams/${encodeURIComponent(teamId)}/channels/${encodeURIComponent(channelId)}/messages`,
    { method: "POST", body: JSON.stringify(reqBody) },
    timeoutMs, signal,
  );
  return {
    status,
    result: body,
    url:    body?.webUrl || null,
  };
}

// ── channel.message.list ───────────────────────────────────────────────
export async function channelMessageList(auth, input, signal) {
  const { teamId, channelId, top = 20, filter, timeoutMs = 20000 } = input || {};
  if (!teamId)    throw new Error("operation=channel.message.list requires teamId");
  if (!channelId) throw new Error("operation=channel.message.list requires channelId");

  const { status, body } = await graphFetch(
    auth,
    `/teams/${encodeURIComponent(teamId)}/channels/${encodeURIComponent(channelId)}/messages${buildListQuery({ top, filter })}`,
    { method: "GET" }, timeoutMs, signal,
  );
  return {
    status,
    result: { messages: body?.value || [], nextLink: body?.["@odata.nextLink"] || null },
    url:    null,
  };
}

// ── chat.list ──────────────────────────────────────────────────────────
export async function chatList(auth, input, signal) {
  const { top = 20, filter, timeoutMs = 20000 } = input || {};
  const { status, body } = await graphFetch(
    auth,
    `/chats${buildListQuery({ top, filter })}`,
    { method: "GET" }, timeoutMs, signal,
  );
  return {
    status,
    result: { chats: body?.value || [], nextLink: body?.["@odata.nextLink"] || null },
    url:    null,
  };
}

// ── chat.message.send ──────────────────────────────────────────────────
// Requires Chat.ReadWrite.All as an app permission (and that the chat
// allows app-only sends — see README).
export async function chatMessageSend(auth, input, signal) {
  const {
    chatId, message, contentType, importance,
    timeoutMs = 20000,
  } = input || {};
  if (!chatId) throw new Error("operation=chat.message.send requires chatId");

  const reqBody = buildMessageBody({ message, contentType, importance });
  // chats don't accept a `subject` field — strip it defensively if the
  // helper added one. (buildMessageBody only adds it when `subject` is
  // passed; chat.message.send doesn't accept subject in its inputs.)
  delete reqBody.subject;

  const { status, body } = await graphFetch(
    auth,
    `/chats/${encodeURIComponent(chatId)}/messages`,
    { method: "POST", body: JSON.stringify(reqBody) },
    timeoutMs, signal,
  );
  return {
    status,
    result: body,
    url:    body?.webUrl || null,
  };
}

// ── chat.message.list ──────────────────────────────────────────────────
export async function chatMessageList(auth, input, signal) {
  const { chatId, top = 20, filter, timeoutMs = 20000 } = input || {};
  if (!chatId) throw new Error("operation=chat.message.list requires chatId");

  const { status, body } = await graphFetch(
    auth,
    `/chats/${encodeURIComponent(chatId)}/messages${buildListQuery({ top, filter })}`,
    { method: "GET" }, timeoutMs, signal,
  );
  return {
    status,
    result: { messages: body?.value || [], nextLink: body?.["@odata.nextLink"] || null },
    url:    null,
  };
}

// Operation → handler map. Single source of truth used by index.js.
export const OPERATIONS = {
  "team.list":            teamList,
  "channel.list":         channelList,
  "channel.create":       channelCreate,
  "channel.message.send": channelMessageSend,
  "channel.message.list": channelMessageList,
  "chat.list":            chatList,
  "chat.message.send":    chatMessageSend,
  "chat.message.list":    chatMessageList,
};
