/** SharePoint actions (specs/office.md#sharepoint). */

import {
  collection,
  drivePath,
  field,
  seg,
  writeOutput,
  type ActionOutput,
  type Graph,
  type Item,
} from "./graph.ts";
import { MAX_DOWNLOAD_BYTES, resolveTarget } from "./download.ts";
import { isRecord, jsonOf, OfficeError, RequestFailure, TooLarge } from "./http.ts";
import type { Input } from "./params.ts";
import { cleanFile } from "./text.ts";

export const MAX_READ_BYTES = 1_048_576;
export const MAX_UPLOAD_BYTES = 4_194_304;

/** specs/office.md#sharepoint: `upload_file` content over the limit, checked before sign-in. */
export function checkUpload(input: Input): void {
  if (input.service !== "sharepoint" || input.action !== "upload_file") return;
  if (Buffer.byteLength(input.content ?? "", "utf8") > MAX_UPLOAD_BYTES) {
    throw new OfficeError(`Office: content exceeds ${MAX_UPLOAD_BYTES} bytes`);
  }
}

/** specs/office.md#sharepoint: `driveId`, else the site's drive, else the user's OneDrive. */
function drive(input: Input): string {
  if (input.driveId !== undefined) return `/drives/${seg(input.driveId)}`;
  if (input.siteId !== undefined) return `/sites/${seg(input.siteId)}/drive`;
  return "/me/drive";
}

function driveItem(source: Record<string, unknown>): Item {
  return {
    id: field(source, "id"),
    name: field(source, "name"),
    type: isRecord(source.folder) ? "folder" : "file",
    size: field(source, "size"),
    modified: field(source, "lastModifiedDateTime"),
    driveId: field(source, "parentReference.driveId"),
    url: field(source, "webUrl"),
  };
}

function hits(body: Record<string, unknown>): { hits: Record<string, unknown>[]; more: boolean } {
  const out: Record<string, unknown>[] = [];
  let more = false;
  for (const response of Array.isArray(body.value) ? body.value : []) {
    const containers = isRecord(response) ? response.hitsContainers : undefined;
    for (const container of Array.isArray(containers) ? containers : []) {
      if (!isRecord(container)) continue;
      if (container.moreResultsAvailable === true) more = true;
      for (const hit of Array.isArray(container.hits) ? container.hits : []) {
        if (isRecord(hit)) out.push(hit);
      }
    }
  }
  return { hits: out, more };
}

async function readFile(input: Input, graph: Graph): Promise<ActionOutput> {
  const meta = await graph.call({
    method: "GET",
    path: `${drive(input)}/items/${seg(input.id ?? "")}`,
  });
  const item = driveItem(meta);
  const url = meta["@microsoft.graph.downloadUrl"];
  const size = typeof meta.size === "number" ? meta.size : 0;
  const notShown = (reason: string): ActionOutput => ({
    kind: "item",
    items: [item],
    more: false,
    note:
      item.url === undefined || item.url === ""
        ? `Not shown: ${reason}.`
        : `Not shown: ${reason}; open ${item.url}`,
  });
  if (size > MAX_READ_BYTES) return notShown(`larger than ${MAX_READ_BYTES} bytes`);
  if (typeof url !== "string" || isRecord(meta.folder)) return notShown("not a text file");
  let response;
  try {
    response = await graph.download(url, MAX_READ_BYTES);
  } catch (error) {
    // specs/office.md#sharepoint: the download is abandoned past the limit; the result says so.
    if (error instanceof TooLarge) return notShown(`larger than ${MAX_READ_BYTES} bytes`);
    throw error;
  }
  let text: string;
  try {
    text = new TextDecoder("utf-8", { fatal: true }).decode(response.bytes);
  } catch {
    // specs/office.md#sharepoint: content that is not UTF-8 is not shown; the result says so.
    return notShown("not a text file");
  }
  if (text.includes("\0")) return notShown("not a text file");
  return { kind: "item", items: [item], more: false, body: cleanFile(text) };
}

/** specs/office.md#sharepoint, specs/office.md#downloads. */
async function downloadFile(input: Input, graph: Graph, cwd: string): Promise<ActionOutput> {
  const meta = await graph.call({
    method: "GET",
    path: `${drive(input)}/items/${seg(input.id ?? "")}`,
  });
  if (isRecord(meta.folder)) {
    throw new OfficeError(
      "Office: sharepoint.download_file saves only files; this item is a folder",
    );
  }
  if (typeof meta.size === "number" && meta.size > MAX_DOWNLOAD_BYTES) {
    throw new RequestFailure(`file exceeds ${MAX_DOWNLOAD_BYTES} bytes`);
  }
  const url = meta["@microsoft.graph.downloadUrl"];
  if (typeof url !== "string" || url.trim() === "") {
    throw new RequestFailure("the item has no download URL");
  }
  const name = typeof meta.name === "string" ? meta.name : "";
  const target = await resolveTarget(cwd, input.saveTo, name);
  const bytes = await graph.save({ url }, target);
  return {
    kind: "item",
    items: [{ ...driveItem(meta), saved: target.relative, bytes: String(bytes) }],
    more: false,
  };
}

export async function runSharePoint(
  input: Input,
  graph: Graph,
  cwd: string,
): Promise<ActionOutput> {
  switch (input.action) {
    case "download_file":
      return downloadFile(input, graph, cwd);
    case "search": {
      const body = await graph.call({
        method: "POST",
        path: "/search/query",
        json: {
          requests: [
            {
              entityTypes: ["driveItem"],
              query: { queryString: input.query },
              from: 0,
              size: input.count,
            },
          ],
        },
      });
      const found = hits(body);
      const items = found.hits.slice(0, input.count).map((hit) => ({
        ...driveItem(isRecord(hit.resource) ? hit.resource : {}),
        summary: field(hit, "summary", true),
      }));
      return { kind: "list", items, more: found.more || found.hits.length > input.count };
    }
    case "list_sites": {
      const body = await graph.call({
        method: "GET",
        path: "/sites",
        query: { search: input.query ?? "*", $top: String(input.count) },
      });
      const { values, more } = collection(body);
      const items = values.map((value) => ({
        id: field(value, "id"),
        name: field(value, "displayName"),
        url: field(value, "webUrl"),
        description: field(value, "description"),
      }));
      return { kind: "list", items, more };
    }
    case "list_files": {
      const path = drivePath(input.path ?? "");
      const body = await graph.call({
        method: "GET",
        path:
          path === "" ? `${drive(input)}/root/children` : `${drive(input)}/root:/${path}:/children`,
        query: { $top: String(input.count) },
      });
      const { values, more } = collection(body);
      return { kind: "list", items: values.map((value) => driveItem(value)), more };
    }
    case "read_file":
      return readFile(input, graph);
    default: {
      const response = await graph.raw({
        method: "PUT",
        path: `${drive(input)}/root:/${drivePath(input.path ?? "")}:/content`,
        headers: { "Content-Type": "text/plain; charset=utf-8" },
        bytes: new TextEncoder().encode(input.content ?? ""),
      });
      const body = jsonOf(response);
      return writeOutput(isRecord(body) ? body : {});
    }
  }
}
