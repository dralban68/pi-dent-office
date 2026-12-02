import assert from "node:assert/strict";
import { mkdirSync, readdirSync } from "node:fs";
import { dirname } from "node:path";
import { test } from "node:test";

import { storePath, writeStore } from "../lib/store.ts";
import { account, tempHome } from "./helpers.ts";

/** specs/office.md#token-store */

test("a failed write leaves no temporary file and reports the error code without the home path", (t) => {
  const home = tempHome(t);
  const path = storePath(home);
  mkdirSync(path, { recursive: true });
  assert.throws(
    () => writeStore(path, [account()]),
    (error: Error) =>
      /^Office: sign-in failed: cannot write the token store: [A-Z]+$/.test(error.message) &&
      !error.message.includes(home),
  );
  assert.deepEqual(readdirSync(dirname(path)), ["tokens.json"]);
});

test("a directory that cannot be created is the same error", (t) => {
  const home = tempHome(t);
  const path = storePath(home);
  mkdirSync(dirname(dirname(path)), { recursive: true });
  writeStore(dirname(path), []);
  assert.throws(() => writeStore(path, []), {
    message: /^Office: sign-in failed: cannot write the token store: [A-Z]+$/,
  });
});
