import assert from "node:assert/strict";
import { mkdtempSync, readFileSync, realpathSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { test } from "node:test";

import { GRAPH, call, json, office, signIn, tempHome, type Reply } from "./helpers.ts";

/** specs/office.md#outlook, specs/office.md#sharepoint, specs/office.md#downloads */

function workspace(t: { after: (fn: () => void) => void }): string {
  const dir = realpathSync(mkdtempSync(join(tmpdir(), "pi-dent-office-cwd-")));
  t.after(() => rmSync(dir, { recursive: true, force: true }));
  return dir;
}

function setup(t: { after: (fn: () => void) => void }, routes: Record<string, Reply>) {
  const home = tempHome(t);
  signIn(home);
  return { o: office(home, routes), cwd: workspace(t) };
}

const ATTACHMENT = `${GRAPH}/me/messages/m1/attachments/a1`;

function attachmentRoutes(type = "#microsoft.graph.fileAttachment", size = 3) {
  return {
    [`GET ${ATTACHMENT}/$value`]: () => new Response(new Uint8Array([1, 2, 3])),
    [`GET ${ATTACHMENT}`]: () =>
      json({
        "@odata.type": type,
        id: "a1",
        name: "re/port?.pdf",
        contentType: "application/pdf",
        size,
        isInline: false,
      }),
  };
}

test("outlook.list_attachments lists type, size and inline without content", async (t) => {
  const { o, cwd } = setup(t, {
    [`GET ${GRAPH}/me/messages/m1/attachments`]: () =>
      json({
        value: [
          {
            "@odata.type": "#microsoft.graph.fileAttachment",
            id: "a1",
            name: "a.pdf",
            contentType: "application/pdf",
            size: 10,
            isInline: true,
          },
          { "@odata.type": "#microsoft.graph.itemAttachment", id: "a2", name: "Fwd", size: 5 },
        ],
      }),
  });
  const { text } = await call(
    o,
    { service: "outlook", action: "list_attachments", id: "m1", count: 5 } as never,
    false,
    undefined,
    undefined,
    cwd,
  );
  const url = new URL(o.requests[0]?.url ?? "");
  assert.equal(url.searchParams.get("$select"), "id,name,contentType,size,isInline");
  assert.equal(url.searchParams.get("$top"), "5");
  assert.equal(
    text,
    [
      "Office: outlook.list_attachments (work account)",
      "id: a1\nname: a.pdf\ntype: file\ncontentType: application/pdf\nsize: 10\ninline: yes",
      "",
      "id: a2\nname: Fwd\ntype: item\nsize: 5",
    ].join("\n"),
  );
});

test("outlook.download_attachment saves the bytes under cwd with Authorization", async (t) => {
  const { o, cwd } = setup(t, attachmentRoutes());
  const { text, result } = await call(
    o,
    { service: "outlook", action: "download_attachment", id: "m1", attachmentId: "a1" } as never,
    false,
    undefined,
    undefined,
    cwd,
  );
  assert.deepEqual([...readFileSync(join(cwd, "re_port_.pdf"))], [1, 2, 3]);
  assert.equal(o.requests[1]?.url, `${ATTACHMENT}/$value`);
  assert.equal(o.requests[1]?.headers.authorization, "Bearer access-1");
  assert.ok(text.endsWith("size: 3\nsaved: re_port_.pdf\nbytes: 3"), text);
  assert.equal(result.details.items[0]?.saved, "re_port_.pdf");
});

test("outlook.download_attachment into a folder given by saveTo", async (t) => {
  const { o, cwd } = setup(t, attachmentRoutes());
  await call(
    o,
    {
      service: "outlook",
      action: "download_attachment",
      id: "m1",
      attachmentId: "a1",
      saveTo: "mail/in/",
    } as never,
    false,
    undefined,
    undefined,
    cwd,
  );
  assert.deepEqual([...readFileSync(join(cwd, "mail", "in", "re_port_.pdf"))], [1, 2, 3]);
});

test("outlook.download_attachment refuses item attachments without a second request", async (t) => {
  const { o, cwd } = setup(t, attachmentRoutes("#microsoft.graph.itemAttachment"));
  await assert.rejects(
    call(
      o,
      { service: "outlook", action: "download_attachment", id: "m1", attachmentId: "a1" } as never,
      false,
      undefined,
      undefined,
      cwd,
    ),
    {
      message: "Office: outlook.download_attachment saves only file attachments; this one is item",
    },
  );
  assert.equal(o.requests.length, 1);
});

test("a download over the limit by its size is not fetched", async (t) => {
  const { o, cwd } = setup(t, attachmentRoutes(undefined, 268_435_457));
  await assert.rejects(
    call(
      o,
      { service: "outlook", action: "download_attachment", id: "m1", attachmentId: "a1" } as never,
      false,
      undefined,
      undefined,
      cwd,
    ),
    { message: "Office: outlook.download_attachment failed: file exceeds 268435456 bytes" },
  );
  assert.equal(o.requests.length, 1);
});

test("a download never replaces an existing file", async (t) => {
  const { o, cwd } = setup(t, attachmentRoutes());
  writeFileSync(join(cwd, "keep.pdf"), "old");
  await assert.rejects(
    call(
      o,
      {
        service: "outlook",
        action: "download_attachment",
        id: "m1",
        attachmentId: "a1",
        saveTo: "keep.pdf",
      } as never,
      false,
      undefined,
      undefined,
      cwd,
    ),
    { message: "Office: keep.pdf already exists; choose another saveTo" },
  );
  assert.equal(readFileSync(join(cwd, "keep.pdf"), "utf8"), "old");
  assert.equal(o.requests.length, 1);
});

test("a failed content request removes the file and reports the status", async (t) => {
  const { o, cwd } = setup(t, {
    ...attachmentRoutes(),
    [`GET ${ATTACHMENT}/$value`]: () =>
      json({ error: { code: "ErrorItemNotFound", message: "gone" } }, 404),
  });
  await assert.rejects(
    call(
      o,
      { service: "outlook", action: "download_attachment", id: "m1", attachmentId: "a1" } as never,
      false,
      undefined,
      undefined,
      cwd,
    ),
    { message: "Office: outlook.download_attachment failed: HTTP 404: ErrorItemNotFound: gone" },
  );
  assert.throws(() => readFileSync(join(cwd, "re_port_.pdf")), { code: "ENOENT" });
});

test("sharepoint.download_file saves the item without Authorization", async (t) => {
  const { o, cwd } = setup(t, {
    [`GET ${GRAPH}/me/drive/items/i1`]: () =>
      json({
        id: "i1",
        name: "deck.pptx",
        size: 2,
        webUrl: "https://sp/deck",
        "@microsoft.graph.downloadUrl": "https://dl/deck",
      }),
    "GET https://dl/deck": () => new Response(new Uint8Array([9, 8])),
  });
  const { text } = await call(
    o,
    { service: "sharepoint", action: "download_file", id: "i1", saveTo: "x/d.pptx" } as never,
    false,
    undefined,
    undefined,
    cwd,
  );
  assert.deepEqual([...readFileSync(join(cwd, "x", "d.pptx"))], [9, 8]);
  assert.equal(o.requests[1]?.headers.authorization, undefined);
  assert.ok(o.requests[1]?.headers["user-agent"]?.startsWith("pi-dent-office/"));
  assert.ok(text.endsWith("saved: x/d.pptx\nbytes: 2"), text);
});

test("an unknown attachment type is unknown, also when it names an object property", async (t) => {
  const { o, cwd } = setup(t, attachmentRoutes("constructor"));
  await assert.rejects(
    call(
      o,
      { service: "outlook", action: "download_attachment", id: "m1", attachmentId: "a1" } as never,
      false,
      undefined,
      undefined,
      cwd,
    ),
    {
      message:
        "Office: outlook.download_attachment saves only file attachments; this one is unknown",
    },
  );
  assert.equal(o.requests.length, 1);
});

test("the tool error shows the access token and the download URL as [redacted]", async (t) => {
  const { o, cwd } = setup(t, {
    [`GET ${GRAPH}/me/drive/items/i1`]: () =>
      json({ id: "i1", name: "a", "@microsoft.graph.downloadUrl": "https://dl/secret-sig" }),
    "GET https://dl/secret-sig": () =>
      json(
        { error: { code: "Bad", message: "saw https://dl/secret-sig and Bearer access-1" } },
        400,
      ),
  });
  await assert.rejects(
    call(
      o,
      { service: "sharepoint", action: "download_file", id: "i1" } as never,
      false,
      undefined,
      undefined,
      cwd,
    ),
    {
      message:
        "Office: sharepoint.download_file failed: HTTP 400: Bad: saw [redacted] and Bearer [redacted]",
    },
  );
});

test("secrets are redacted before the error message is cut", async (t) => {
  const { o, cwd } = setup(t, {
    [`GET ${GRAPH}/me/drive/items/i1`]: () =>
      json({ error: { code: "Bad", message: `${"x".repeat(296)} access-1` } }, 400),
  });
  await assert.rejects(
    call(
      o,
      { service: "sharepoint", action: "download_file", id: "i1" } as never,
      false,
      undefined,
      undefined,
      cwd,
    ),
    (error: Error) => !error.message.includes("acc") && error.message.endsWith(" [re…"),
  );
});

test("sharepoint.download_file refuses a folder and an item without a download URL", async (t) => {
  const { o, cwd } = setup(t, {
    [`GET ${GRAPH}/me/drive/items/f1`]: () => json({ id: "f1", name: "F", folder: {} }),
    [`GET ${GRAPH}/me/drive/items/i2`]: () => json({ id: "i2", name: "n", size: 1 }),
    [`GET ${GRAPH}/me/drive/items/i3`]: () =>
      json({ id: "i3", name: "n", size: 1, "@microsoft.graph.downloadUrl": " " }),
  });
  const download = (id: string) =>
    call(
      o,
      { service: "sharepoint", action: "download_file", id } as never,
      false,
      undefined,
      undefined,
      cwd,
    );
  await assert.rejects(download("f1"), {
    message: "Office: sharepoint.download_file saves only files; this item is a folder",
  });
  for (const id of ["i2", "i3"]) {
    await assert.rejects(download(id), {
      message: "Office: sharepoint.download_file failed: the item has no download URL",
    });
  }
  assert.equal(o.requests.length, 3);
});
