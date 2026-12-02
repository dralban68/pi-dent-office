/** Teams actions (specs/office.md#teams). */

import {
  collection,
  field,
  seg,
  writeOutput,
  type ActionOutput,
  type Graph,
  type Item,
} from "./graph.ts";
import type { Input } from "./params.ts";
import { cleanBody } from "./text.ts";

function chatMessage(source: Record<string, unknown>): Item {
  const body = source.body;
  const content =
    typeof body === "object" && body !== null && "content" in body ? body.content : "";
  const html =
    typeof body === "object" &&
    body !== null &&
    "contentType" in body &&
    body.contentType === "html";
  return {
    id: field(source, "id"),
    from: field(source, "from.user.displayName") || field(source, "from.application.displayName"),
    sent: field(source, "createdDateTime"),
    type: field(source, "messageType") === "message" ? "" : field(source, "messageType"),
    text: typeof content === "string" ? cleanBody(content, html) : "",
  };
}

function members(source: unknown): string {
  if (!Array.isArray(source)) return "";
  return source
    .map((member) => field(member, "displayName"))
    .filter(Boolean)
    .join(", ");
}

export async function runTeams(input: Input, graph: Graph): Promise<ActionOutput> {
  const top = { $top: String(input.count) };
  const team = seg(input.teamId ?? "");
  const channel = seg(input.channelId ?? "");
  const chat = seg(input.chatId ?? "");
  switch (input.action) {
    case "list_teams": {
      const { values, more } = collection(
        await graph.call({ method: "GET", path: "/me/joinedTeams" }),
      );
      const items = values.slice(0, input.count).map((value) => ({
        id: field(value, "id"),
        name: field(value, "displayName"),
        description: field(value, "description"),
      }));
      return { kind: "list", items, more: more || values.length > input.count };
    }
    case "list_channels": {
      const { values, more } = collection(
        await graph.call({ method: "GET", path: `/teams/${team}/channels` }),
      );
      const items = values.map((value) => ({
        id: field(value, "id"),
        name: field(value, "displayName"),
        description: field(value, "description"),
        membership: field(value, "membershipType"),
      }));
      return { kind: "list", items, more };
    }
    case "list_channel_messages": {
      const body = await graph.call({
        method: "GET",
        path: `/teams/${team}/channels/${channel}/messages`,
        query: top,
      });
      const { values, more } = collection(body);
      return { kind: "list", items: values.map((value) => chatMessage(value)), more };
    }
    case "list_chats": {
      const body = await graph.call({
        method: "GET",
        path: "/me/chats",
        query: { ...top, $expand: "members" },
      });
      const { values, more } = collection(body);
      const items = values.map((value) => ({
        id: field(value, "id"),
        topic: field(value, "topic"),
        type: field(value, "chatType"),
        members: members(value.members),
        updated: field(value, "lastUpdatedDateTime"),
      }));
      return { kind: "list", items, more };
    }
    case "list_chat_messages": {
      const body = await graph.call({ method: "GET", path: `/chats/${chat}/messages`, query: top });
      const { values, more } = collection(body);
      return { kind: "list", items: values.map((value) => chatMessage(value)), more };
    }
    default: {
      const path =
        input.action === "send_channel_message"
          ? `/teams/${team}/channels/${channel}/messages`
          : `/chats/${chat}/messages`;
      const json = { body: { contentType: "text", content: input.body } };
      return writeOutput(await graph.call({ method: "POST", path, json }));
    }
  }
}
