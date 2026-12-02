/** Outlook mail actions (specs/office.md#outlook). */

import {
  bodyText,
  collection,
  field,
  people,
  person,
  recipients,
  seg,
  writeOutput,
  type ActionOutput,
  type Graph,
  type Item,
} from "./graph.ts";
import type { Input } from "./params.ts";

const TEXT_BODY = { Prefer: 'outlook.body-content-type="text"' };

function message(source: Record<string, unknown>): Item {
  return {
    id: field(source, "id"),
    subject: field(source, "subject"),
    from: person(source.from),
    received: field(source, "receivedDateTime"),
    read: source.isRead === true ? "yes" : "no",
    attachments: source.hasAttachments === true ? "yes" : "",
    preview: field(source, "bodyPreview"),
  };
}

export async function runOutlook(input: Input, graph: Graph): Promise<ActionOutput> {
  switch (input.action) {
    case "list_messages": {
      const query: Record<string, string> = {
        $top: String(input.count),
        $select: "id,subject,from,receivedDateTime,isRead,hasAttachments,bodyPreview",
      };
      if (input.query === undefined) query.$orderby = "receivedDateTime desc";
      else query.$search = `"${input.query.replaceAll('"', "")}"`;
      const body = await graph.call({
        method: "GET",
        path: `/me/mailFolders/${seg(input.folder ?? "inbox")}/messages`,
        query,
        headers: TEXT_BODY,
      });
      const { values, more } = collection(body);
      return { kind: "list", items: values.map((value) => message(value)), more };
    }
    case "get_message": {
      const body = await graph.call({
        method: "GET",
        path: `/me/messages/${seg(input.id ?? "")}`,
        query: {
          $select:
            "id,subject,from,toRecipients,ccRecipients,receivedDateTime,isRead,hasAttachments,webLink,body",
        },
        headers: TEXT_BODY,
      });
      const item: Item = {
        id: field(body, "id"),
        subject: field(body, "subject"),
        from: person(body.from),
        to: people(body.toRecipients),
        cc: people(body.ccRecipients),
        received: field(body, "receivedDateTime"),
        attachments: body.hasAttachments === true ? "yes" : "",
        link: field(body, "webLink"),
      };
      return { kind: "item", items: [item], more: false, body: bodyText(body.body) };
    }
    case "send_message": {
      const message_: Record<string, unknown> = {
        subject: input.subject,
        body: { contentType: "Text", content: input.body },
        toRecipients: recipients(input.to ?? []),
      };
      if ((input.cc ?? []).length > 0) message_.ccRecipients = recipients(input.cc ?? []);
      await graph.call({
        method: "POST",
        path: "/me/sendMail",
        json: { message: message_, saveToSentItems: true },
      });
      return writeOutput({});
    }
    default: {
      const verb = input.replyAll ? "replyAll" : "reply";
      await graph.call({
        method: "POST",
        path: `/me/messages/${seg(input.id ?? "")}/${verb}`,
        json: { comment: input.body },
      });
      return writeOutput({});
    }
  }
}
