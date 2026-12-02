import assert from "node:assert/strict";
import { test } from "node:test";

import { DEFAULT_CLIENT_ID, parseLayer, resolveConfig } from "../lib/config.ts";

/** specs/office.md#configuration */

const layer = (office: unknown) => parseLayer("/p/pi-dent.conf", JSON.stringify({ office }), "/p");

test("defaults: the Graph CLI client, organizations, default scopes plus the sign-in scopes", () => {
  const config = resolveConfig({});
  assert.equal(config.clientId, DEFAULT_CLIENT_ID);
  assert.equal(config.tenant, "organizations");
  assert.ok(config.scopes.includes("Mail.Send"));
  for (const scope of ["offline_access", "openid", "profile"])
    assert.ok(config.scopes.includes(scope));
  assert.deepEqual(config.diagnostics, []);
});

test("environment variables apply, and a configuration key wins over them", () => {
  const env = {
    PI_DENT_OFFICE_CLIENT_ID: "11111111-1111-1111-1111-111111111111",
    PI_DENT_OFFICE_TENANT: "contoso.onmicrosoft.com",
  };
  assert.equal(resolveConfig({}, env).tenant, "contoso.onmicrosoft.com");
  const config = resolveConfig(
    { project: layer({ clientId: "22222222-2222-2222-2222-222222222222" }) },
    env,
  );
  assert.equal(config.clientId, "22222222-2222-2222-2222-222222222222");
});

test("invalid values and unknown keys are diagnostics and fall back", () => {
  const config = resolveConfig({ project: layer({ clientId: "nope", scopes: [], extra: 1 }) });
  assert.equal(config.clientId, DEFAULT_CLIENT_ID);
  assert.deepEqual(config.diagnostics, [
    "/p/pi-dent.conf: office.clientId must be a UUID",
    "/p/pi-dent.conf: office.scopes must be a non-empty array of scope names",
    "/p/pi-dent.conf: office has unknown keys extra",
  ]);
});

test("configured scopes replace the defaults; sign-in scopes are added once", () => {
  const config = resolveConfig({ project: layer({ scopes: ["Mail.Read", "offline_access"] }) });
  assert.deepEqual(config.scopes, ["Mail.Read", "offline_access", "openid", "profile"]);
});
