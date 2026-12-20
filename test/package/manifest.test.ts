import assert from "node:assert/strict";
import {
  cpSync,
  mkdirSync,
  mkdtempSync,
  readdirSync,
  readFileSync,
  rmSync,
  symlinkSync,
} from "node:fs";
import { tmpdir } from "node:os";
import { dirname, join } from "node:path";
import { test } from "node:test";
import { discoverAndLoadExtensions } from "@earendil-works/pi-coding-agent";
import { fileURLToPath } from "node:url";

/**
 * Package manifest of specs/office.md#package: what the host installs, what it provides, that
 * every bare runtime import names a dependency or a peer, and that the entry loads with the
 * development and peer dependencies absent.
 */

const root = join(dirname(fileURLToPath(import.meta.url)), "..", "..");
const manifest = JSON.parse(readFileSync(join(root, "package.json"), "utf8")) as {
  files: string[];
  dependencies: Record<string, string>;
  peerDependencies: Record<string, string>;
};

/** The packages the host provides itself (specs/office.md#package). */
const HOST_PACKAGES = [
  "@earendil-works/pi-ai",
  "@earendil-works/pi-agent-core",
  "@earendil-works/pi-coding-agent",
  "@earendil-works/pi-tui",
  "typebox",
];

test("host-provided packages are peers with the range *, never dependencies", () => {
  for (const name of HOST_PACKAGES) {
    assert.equal(manifest.dependencies[name], undefined, `${name} is a dependency`);
    assert.equal(manifest.peerDependencies[name], "*", `${name} is not a peer with range *`);
  }
});

/** The entry module and the runtime modules it loads (specs/office.md#package). */
function runtimeFiles(): string[] {
  const files = ["index.ts"];
  const walk = (dir: string): void => {
    for (const entry of readdirSync(join(root, dir), { withFileTypes: true })) {
      const path = join(dir, entry.name);
      if (entry.isDirectory()) walk(path);
      else if (entry.name.endsWith(".ts")) files.push(path);
    }
  };
  walk("lib");
  return files;
}

const FROM = /\bfrom\s*(["'])([^"']+)\1/g;
const DYNAMIC = /\bimport\s*\(\s*(["'])([^"']+)\1\s*\)/g;
const SIDE_EFFECT = /\bimport\s*(["'])([^"']+)\1/g;
const TYPE_ONLY = /\b(?:import|export)\s+type[\s\S]*?from\s*(["'])[^"']*\1\s*;?/g;

/** The bare specifiers of the source's runtime imports: no `node:` builtins, no relative paths. */
function bareImports(source: string): string[] {
  const scanned = source.replace(TYPE_ONLY, "");
  const found: string[] = [];
  for (const pattern of [FROM, DYNAMIC, SIDE_EFFECT]) {
    for (const match of scanned.matchAll(pattern)) {
      const specifier = match[2];
      if (specifier !== undefined && !/^(?:node:|\.{1,2}\/)/.test(specifier)) {
        found.push(specifier);
      }
    }
  }
  return [...new Set(found)];
}

/** The package a bare specifier names: `@scope/name` keeps its first two segments. */
function packageName(specifier: string): string {
  const [first = "", second = ""] = specifier.split("/");
  return first.startsWith("@") ? `${first}/${second}` : first;
}

test("every bare runtime import names a dependency or a peer", () => {
  // specs/office.md#package: the entry's modules import only packages in dependencies or
  // host-provided packages (peers). The host install omits devDependencies, so a development-only
  // import fails on a clean install even where the staged load test's closure reaches it.
  let scanned = 0;
  for (const file of runtimeFiles()) {
    const source = readFileSync(join(root, file), "utf8");
    for (const specifier of bareImports(source)) {
      scanned += 1;
      const name = packageName(specifier);
      assert.ok(
        name in manifest.dependencies || name in manifest.peerDependencies,
        `${file}: ${specifier} — ${name} is neither a dependency nor a peer`,
      );
    }
  }
  assert.ok(scanned > 0, "the import scan matched nothing: its patterns are broken");
});

test("the entry module loads with only the dependencies installed", async (t) => {
  // specs/office.md#package: the host installs the package's dependencies and provides the
  // peer packages itself, so the entry must load with devDependencies and peerDependencies absent.
  const stage = mkdtempSync(join(tmpdir(), "pi-dent-office-load-"));
  t.after(() => rmSync(stage, { recursive: true, force: true }));
  cpSync(join(root, "package.json"), join(stage, "package.json"));
  for (const entry of manifest.files) {
    cpSync(join(root, entry), join(stage, entry), { recursive: true });
  }
  const stageModules = join(stage, "node_modules");
  mkdirSync(stageModules);
  for (const name of Object.keys(manifest.dependencies)) {
    const target = join(stageModules, name);
    mkdirSync(dirname(target), { recursive: true });
    symlinkSync(join(root, "node_modules", name), target, "dir");
  }
  const result = await discoverAndLoadExtensions(
    [join(stage, "index.ts")],
    stage,
    // Why: an empty agent dir keeps the user's global extensions out of the count.
    join(stage, "agent"),
  );
  assert.deepEqual(result.errors, []);
  assert.equal(result.extensions.length, 1);
});
