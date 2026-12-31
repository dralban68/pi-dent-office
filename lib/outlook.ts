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
import { MAX_DOWNLOAD_BYTES, resolveTarget } from "./download.ts";
import { OfficeError, RequestFailure } from "./http.ts";
import type { Input } from "./params.ts";

const TEXT_BODY = { Prefer: 'outlook.body-content-type="text"' };
const ATTACHMENT_FIELDS = "id,name,contentType,size,isInline";
const ATTACHMENT_TYPES: Readonly<Record<string, string>> = {
  "#microsoft.graph.fileAttachment": "file",
  "#microsoft.graph.itemAttachment": "item",
  "#microsoft.graph.referenceAttachment": "link",
};

function attachment(source: Record<string, unknown>): Item {
  const odataType = source["@odata.type"];
  return {
    id: field(source, "id"),
    name: field(source, "name"),
    type:
      typeof odataType === "string" && Object.hasOwn(ATTACHMENT_TYPES, odataType)
        ? (ATTACHMENT_TYPES[odataType] ?? "")
        : "",
    contentType: field(source, "contentType"),
    size: field(source, "size"),
    inline: source.isInline === true ? "yes" : "",
  };
}

/** specs/office.md#outlook, specs/office.md#downloads. */
async function downloadAttachment(input: Input, graph: Graph, cwd: string): Promise<ActionOutput> {
  const path = `/me/messages/${seg(input.id ?? "")}/attachments/${seg(input.attachmentId ?? "")}`;
  const meta = await graph.call({ method: "GET", path, query: { $select: ATTACHMENT_FIELDS } });
  const item = attachment(meta);
  if (item.type !== "file") {
    throw new OfficeError(
      `Office: outlook.download_attachment saves only file attachments; this one is ${item.type || "unknown"}`,
    );
  }
  if (typeof meta.size === "number" && meta.size > MAX_DOWNLOAD_BYTES) {
    throw new RequestFailure(`file exceeds ${MAX_DOWNLOAD_BYTES} bytes`);
  }
  const name = typeof meta.name === "string" ? meta.name : "";
  const target = await resolveTarget(cwd, input.saveTo, name);
  const bytes = await graph.save({ graphPath: `${path}/$value` }, target);
  return {
    kind: "item",
    items: [{ ...item, saved: target.relative, bytes: String(bytes) }],
    more: false,
  };
}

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

function textMessage(input: Input): Record<string, unknown> {
  const { to = [], cc = [] } = input;
  return {
    subject: input.subject,
    body: { contentType: "Text", content: input.body },
    ...(to.length > 0 ? { toRecipients: recipients(to) } : {}),
    ...(cc.length > 0 ? { ccRecipients: recipients(cc) } : {}),
  };
}

export async function runOutlook(input: Input, graph: Graph, cwd: string): Promise<ActionOutput> {
  switch (input.action) {
    case "list_attachments": {
      const body = await graph.call({
        method: "GET",
        path: `/me/messages/${seg(input.id ?? "")}/attachments`,
        query: { $top: String(input.count), $select: ATTACHMENT_FIELDS },
      });
      const { values, more } = collection(body);
      return { kind: "list", items: values.map((value) => attachment(value)), more };
    }
    case "download_attachment":
      return downloadAttachment(input, graph, cwd);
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
      await graph.call({
        method: "POST",
        path: "/me/sendMail",
        json: { message: textMessage(input), saveToSentItems: true },
      });
      return writeOutput({});
    }
    case "create_draft":
      return writeOutput(
        await graph.call({ method: "POST", path: "/me/messages", json: textMessage(input) }),
      );
    case "create_reply_draft": {
      const verb = input.replyAll ? "createReplyAll" : "createReply";
      return writeOutput(
        await graph.call({
          method: "POST",
          path: `/me/messages/${seg(input.id ?? "")}/${verb}`,
          json: { comment: input.body },
        }),
      );
    }
    case "send_draft":
      await graph.call({ method: "POST", path: `/me/messages/${seg(input.id ?? "")}/send` });
      return writeOutput({});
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
