import assert from "node:assert/strict";
import { test } from "node:test";

import { DEFAULT_CLIENT_ID, parseLayer, resolveConfig } from "../lib/config.ts";

/** specs/office.md#configuration */

const layer = (office: unknown) => parseLayer("/p/pi-dent.conf", JSON.stringify({ office }), "/p");

test("defaults: the Graph CLI client; work on organizations, personal on consumers", () => {
  const config = resolveConfig({});
  assert.equal(config.work.clientId, DEFAULT_CLIENT_ID);
  assert.equal(config.work.tenant, "organizations");
  assert.equal(config.personal.tenant, "consumers");
  assert.equal(config.personal.clientId, DEFAULT_CLIENT_ID);
  assert.ok(config.work.scopes.includes("Sites.ReadWrite.All"));
  assert.ok(!config.personal.scopes.includes("Sites.ReadWrite.All"));
  for (const scope of ["offline_access", "openid", "profile"]) {
    assert.ok(config.work.scopes.includes(scope));
    assert.ok(config.personal.scopes.includes(scope));
  }
  assert.equal(config.defaultAccount, undefined);
  assert.deepEqual(config.diagnostics, []);
});

test("environment variables apply, and a configuration key wins over them", () => {
  const env = {
    PI_DENT_OFFICE_CLIENT_ID: "11111111-1111-1111-1111-111111111111",
    PI_DENT_OFFICE_TENANT: "contoso.onmicrosoft.com",
    PI_DENT_OFFICE_ACCOUNT: "personal",
  };
  const fromEnv = resolveConfig({}, env);
  assert.equal(fromEnv.work.tenant, "contoso.onmicrosoft.com");
  assert.equal(fromEnv.personal.tenant, "consumers");
  assert.equal(fromEnv.defaultAccount, "personal");
  const config = resolveConfig(
    {
      project: layer({ clientId: "22222222-2222-2222-2222-222222222222", defaultAccount: "work" }),
    },
    env,
  );
  assert.equal(config.personal.clientId, "22222222-2222-2222-2222-222222222222");
  assert.equal(config.defaultAccount, "work");
});

test("invalid values and unknown keys are diagnostics and fall back", () => {
  const config = resolveConfig(
    { project: layer({ clientId: "nope", scopes: [], defaultAccount: "school", extra: 1 }) },
    { PI_DENT_OFFICE_TENANT: "not a tenant" },
  );
  assert.equal(config.work.clientId, DEFAULT_CLIENT_ID);
  assert.equal(config.work.tenant, "organizations");
  assert.deepEqual(config.diagnostics, [
    "pi-dent-office: PI_DENT_OFFICE_TENANT must be common, organizations, consumers, a UUID or a domain",
    "pi-dent-office: /p/pi-dent.conf: office.clientId must be a UUID",
    "pi-dent-office: /p/pi-dent.conf: office.scopes must be a non-empty array of scope names",
    "pi-dent-office: /p/pi-dent.conf: office.defaultAccount must be work or personal",
    "pi-dent-office: /p/pi-dent.conf: office has unknown keys extra",
  ]);
});

test("configured scopes replace each kind's defaults; sign-in scopes are added once", () => {
  const config = resolveConfig({
    project: layer({ scopes: ["Mail.Read", "offline_access"], personalScopes: ["Mail.Read"] }),
  });
  assert.deepEqual(config.work.scopes, ["Mail.Read", "offline_access", "openid", "profile"]);
  assert.deepEqual(config.personal.scopes, ["Mail.Read", "offline_access", "openid", "profile"]);
});

test("office.confirmWrites is a boolean, false by default", () => {
  assert.equal(resolveConfig({}).confirmWrites, false);
  assert.equal(resolveConfig({ project: layer({ confirmWrites: true }) }).confirmWrites, true);
  const bad = resolveConfig({ project: layer({ confirmWrites: "yes" }) });
  assert.equal(bad.confirmWrites, false);
  assert.deepEqual(bad.diagnostics, [
    "pi-dent-office: /p/pi-dent.conf: office.confirmWrites must be a boolean",
  ]);
});
