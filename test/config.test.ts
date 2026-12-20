import assert from "node:assert/strict";
import { test } from "node:test";

import { join, resolve } from "node:path";

import {
  DEFAULT_CLIENT_ID,
  loadOfficeConfig,
  parseLayer,
  piDentDir,
  resolveConfig,
} from "../lib/config.ts";

/** specs/office.md#configuration */

const layerAt = (path: string, office: unknown) =>
  parseLayer(path, JSON.stringify({ office }), "/p");
const layer = (office: unknown) => layerAt("/p/pi-dent.conf", office);
const A = "11111111-1111-1111-1111-111111111111";
const B = "22222222-2222-2222-2222-222222222222";
const FORM_TENANT = "common, organizations, a UUID or a domain";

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

test("piDentDir: PI_DENT_DIR is used as given when it has a non-whitespace character", () => {
  assert.equal(piDentDir({ PI_DENT_DIR: "/x/y" }, "/h"), "/x/y");
  assert.equal(piDentDir({ PI_DENT_DIR: " /x " }, "/h"), resolve(" /x "));
});

test("piDentDir: a relative PI_DENT_DIR resolves against the process working directory", () => {
  assert.equal(piDentDir({ PI_DENT_DIR: "rel/d" }, "/h"), join(process.cwd(), "rel", "d"));
  const read: string[] = [];
  loadOfficeConfig({
    cwd: "/p",
    homeDir: "/h",
    env: { PI_DENT_DIR: "rel" },
    readFile: (path) => {
      read.push(path);
      return undefined;
    },
  });
  assert.equal(read[0], join(process.cwd(), "rel", "pi-dent.conf"));
});

test("piDentDir: unset, empty or whitespace-only PI_DENT_DIR is <home>/.pi/pi-dent", () => {
  const fallback = join("/h", ".pi", "pi-dent");
  assert.equal(piDentDir({}, "/h"), fallback);
  assert.equal(piDentDir({ PI_DENT_DIR: "" }, "/h"), fallback);
  assert.equal(piDentDir({ PI_DENT_DIR: " \t" }, "/h"), fallback);
});

test("loadOfficeConfig: the global layer is <PI_DENT_DIR>/pi-dent.conf", () => {
  const read: string[] = [];
  loadOfficeConfig({
    cwd: "/p",
    homeDir: "/h",
    env: { PI_DENT_DIR: "/d" },
    readFile: (path) => {
      read.push(path);
      return undefined;
    },
  });
  assert.deepEqual(read, [
    join("/d", "pi-dent.conf"),
    join("/p", ".pi", "pi-dent", "pi-dent.conf"),
  ]);
});

test("each kind takes its own client ID, tenant and scopes", () => {
  const config = resolveConfig({
    project: layer({
      work: { clientId: A, tenant: "contoso.onmicrosoft.com", scopes: ["Mail.Read"] },
      personal: { clientId: B, scopes: ["Files.Read", "openid"] },
    }),
  });
  assert.equal(config.work.clientId, A);
  assert.equal(config.work.tenant, "contoso.onmicrosoft.com");
  assert.deepEqual(config.work.scopes, ["Mail.Read", "offline_access", "openid", "profile"]);
  assert.equal(config.personal.clientId, B);
  assert.equal(config.personal.tenant, "consumers");
  assert.deepEqual(config.personal.scopes, ["Files.Read", "openid", "offline_access", "profile"]);
  assert.deepEqual(config.diagnostics, []);
});

test("one kind left out keeps the default client", () => {
  const config = resolveConfig({ project: layer({ work: { clientId: A } }) });
  assert.equal(config.work.clientId, A);
  assert.equal(config.personal.clientId, DEFAULT_CLIENT_ID);
});

test("placeholders in string values are expanded", () => {
  const config = parseLayer(
    "/p/pi-dent.conf",
    JSON.stringify({ office: { work: { clientId: "${env.MY_ID}" } } }),
    "/p",
    { MY_ID: A },
  );
  assert.equal(resolveConfig({ project: config }).work.clientId, A);
});

test("environment variables apply per kind, and a configuration key wins over them", () => {
  const env = {
    PI_DENT_OFFICE_WORK_CLIENT_ID: A,
    PI_DENT_OFFICE_WORK_TENANT: "contoso.onmicrosoft.com",
    PI_DENT_OFFICE_PERSONAL_CLIENT_ID: B,
    PI_DENT_OFFICE_ACCOUNT: "personal",
  };
  const fromEnv = resolveConfig({}, env);
  assert.equal(fromEnv.work.clientId, A);
  assert.equal(fromEnv.work.tenant, "contoso.onmicrosoft.com");
  assert.equal(fromEnv.personal.clientId, B);
  assert.equal(fromEnv.personal.tenant, "consumers");
  assert.equal(fromEnv.defaultAccount, "personal");
  assert.deepEqual(fromEnv.diagnostics, []);
  const config = resolveConfig(
    {
      project: layer({
        work: { clientId: B },
        personal: { clientId: A },
        defaultAccount: "work",
      }),
    },
    env,
  );
  assert.equal(config.work.clientId, B);
  assert.equal(config.work.tenant, "contoso.onmicrosoft.com");
  assert.equal(config.personal.clientId, A);
  assert.equal(config.defaultAccount, "work");
});

test("project values override global ones key by key", () => {
  const config = resolveConfig({
    global: layerAt("/g/pi-dent.conf", { work: { clientId: A, tenant: "common" } }),
    project: layer({ work: { clientId: B } }),
  });
  assert.equal(config.work.clientId, B);
  assert.equal(config.work.tenant, "common");
});

test("wrong values are diagnostics in table order and fall back", () => {
  const config = resolveConfig(
    {
      project: layer({
        work: { clientId: "nope", tenant: "not a tenant", scopes: [] },
        personal: { clientId: 5, scopes: ["a b"] },
        defaultAccount: "school",
        confirmWrites: "yes",
      }),
    },
    {
      PI_DENT_OFFICE_WORK_CLIENT_ID: "bad",
      PI_DENT_OFFICE_WORK_TENANT: "bad tenant",
      PI_DENT_OFFICE_PERSONAL_CLIENT_ID: "worse",
      PI_DENT_OFFICE_ACCOUNT: "school",
    },
  );
  assert.equal(config.work.clientId, DEFAULT_CLIENT_ID);
  assert.equal(config.work.tenant, "organizations");
  assert.equal(config.personal.clientId, DEFAULT_CLIENT_ID);
  assert.equal(config.confirmWrites, false);
  assert.deepEqual(config.diagnostics, [
    "pi-dent-office: PI_DENT_OFFICE_WORK_CLIENT_ID must be a UUID",
    `pi-dent-office: PI_DENT_OFFICE_WORK_TENANT must be ${FORM_TENANT}`,
    "pi-dent-office: PI_DENT_OFFICE_PERSONAL_CLIENT_ID must be a UUID",
    "pi-dent-office: PI_DENT_OFFICE_ACCOUNT must be work or personal",
    "pi-dent-office: /p/pi-dent.conf: office.work.clientId must be a UUID",
    `pi-dent-office: /p/pi-dent.conf: office.work.tenant must be ${FORM_TENANT}`,
    "pi-dent-office: /p/pi-dent.conf: office.work.scopes must be a non-empty array of scope names",
    "pi-dent-office: /p/pi-dent.conf: office.personal.clientId must be a UUID",
    "pi-dent-office: /p/pi-dent.conf: office.personal.scopes must be a non-empty array of scope names",
    "pi-dent-office: /p/pi-dent.conf: office.defaultAccount must be work or personal",
    "pi-dent-office: /p/pi-dent.conf: office.confirmWrites must be a boolean",
  ]);
});

test("office, office.work and office.personal must be objects", () => {
  assert.deepEqual(resolveConfig({ project: layer("x") }).diagnostics, [
    "pi-dent-office: /p/pi-dent.conf: office must be an object",
  ]);
  const config = resolveConfig({ project: layer({ work: "x", personal: [] }) });
  assert.equal(config.work.clientId, DEFAULT_CLIENT_ID);
  assert.deepEqual(config.diagnostics, [
    "pi-dent-office: /p/pi-dent.conf: office.work must be an object",
    "pi-dent-office: /p/pi-dent.conf: office.personal must be an object",
  ]);
});

test("unknown keys of office, office.work and office.personal, sorted", () => {
  const config = resolveConfig({
    project: layer({
      zeta: 1,
      extra: 1,
      work: { tenant2: 1, clientId: A, b: 2 },
      personal: { tenant: "common", c: 3 },
    }),
  });
  assert.equal(config.work.clientId, A);
  assert.deepEqual(config.diagnostics, [
    "pi-dent-office: /p/pi-dent.conf: office has unknown keys extra, zeta",
    "pi-dent-office: /p/pi-dent.conf: office.work has unknown keys b, tenant2",
    "pi-dent-office: /p/pi-dent.conf: office.personal has unknown keys c, tenant",
  ]);
});

test("keys of the flat layout are no longer read", () => {
  const config = resolveConfig({
    project: layer({
      clientId: A,
      tenant: "common",
      scopes: ["Mail.Read"],
      personalScopes: ["Mail.Read"],
    }),
  });
  assert.equal(config.work.clientId, DEFAULT_CLIENT_ID);
  assert.equal(config.work.tenant, "organizations");
  assert.ok(config.work.scopes.includes("Sites.ReadWrite.All"));
  assert.deepEqual(config.diagnostics, [
    "pi-dent-office: /p/pi-dent.conf: office.clientId is no longer read; use office.work.clientId and office.personal.clientId",
    "pi-dent-office: /p/pi-dent.conf: office.tenant is no longer read; use office.work.tenant",
    "pi-dent-office: /p/pi-dent.conf: office.scopes is no longer read; use office.work.scopes",
    "pi-dent-office: /p/pi-dent.conf: office.personalScopes is no longer read; use office.personal.scopes",
  ]);
});

test("the old environment variables are no longer read", () => {
  const config = resolveConfig(
    {},
    { PI_DENT_OFFICE_CLIENT_ID: A, PI_DENT_OFFICE_TENANT: "common", PI_DENT_OFFICE_ACCOUNT: "" },
  );
  assert.equal(config.work.clientId, DEFAULT_CLIENT_ID);
  assert.equal(config.work.tenant, "organizations");
  assert.deepEqual(config.diagnostics, [
    "pi-dent-office: PI_DENT_OFFICE_CLIENT_ID is no longer read; use PI_DENT_OFFICE_WORK_CLIENT_ID and PI_DENT_OFFICE_PERSONAL_CLIENT_ID",
    "pi-dent-office: PI_DENT_OFFICE_TENANT is no longer read; use PI_DENT_OFFICE_WORK_TENANT",
  ]);
  assert.deepEqual(resolveConfig({}, { PI_DENT_OFFICE_CLIENT_ID: " " }).diagnostics, []);
});

test("diagnostics: environment first, then global layer, then project layer", () => {
  const config = resolveConfig(
    {
      global: layerAt("/g/pi-dent.conf", { confirmWrites: 1, work: { clientId: "x" }, bogus: 1 }),
      project: layer({ defaultAccount: "x", tenant: "common" }),
    },
    { PI_DENT_OFFICE_PERSONAL_CLIENT_ID: "bad" },
  );
  assert.deepEqual(config.diagnostics, [
    "pi-dent-office: PI_DENT_OFFICE_PERSONAL_CLIENT_ID must be a UUID",
    "pi-dent-office: /g/pi-dent.conf: office.work.clientId must be a UUID",
    "pi-dent-office: /g/pi-dent.conf: office.confirmWrites must be a boolean",
    "pi-dent-office: /g/pi-dent.conf: office has unknown keys bogus",
    "pi-dent-office: /p/pi-dent.conf: office.defaultAccount must be work or personal",
    "pi-dent-office: /p/pi-dent.conf: office.tenant is no longer read; use office.work.tenant",
  ]);
});

test("an invalid office.work.clientId falls back to a valid environment value", () => {
  const config = resolveConfig(
    { project: layer({ work: { clientId: "bad" } }) },
    { PI_DENT_OFFICE_WORK_CLIENT_ID: A },
  );
  assert.equal(config.work.clientId, A);
  assert.deepEqual(config.diagnostics, [
    "pi-dent-office: /p/pi-dent.conf: office.work.clientId must be a UUID",
  ]);
});

test("a nested key is attributed to the layer that set it", () => {
  const config = resolveConfig({
    global: layerAt("/g/pi-dent.conf", { work: { clientId: "bad" } }),
    project: layer({ work: { tenant: "common" } }),
  });
  assert.equal(config.work.tenant, "common");
  assert.deepEqual(config.diagnostics, [
    "pi-dent-office: /g/pi-dent.conf: office.work.clientId must be a UUID",
  ]);
});

test("a key invalid in both layers gives one diagnostic naming the project file", () => {
  const config = resolveConfig({
    global: layerAt("/g/pi-dent.conf", { work: { clientId: "bad" } }),
    project: layer({ work: { clientId: "worse" } }),
  });
  assert.deepEqual(config.diagnostics, [
    "pi-dent-office: /p/pi-dent.conf: office.work.clientId must be a UUID",
  ]);
});

test("unknown keys spread over both layers give one diagnostic per layer, global first", () => {
  const config = resolveConfig({
    global: layerAt("/g/pi-dent.conf", { gone: 1, work: { g: 1 } }),
    project: layer({ other: 1, work: { p: 1 } }),
  });
  assert.deepEqual(config.diagnostics, [
    "pi-dent-office: /g/pi-dent.conf: office has unknown keys gone",
    "pi-dent-office: /g/pi-dent.conf: office.work has unknown keys g",
    "pi-dent-office: /p/pi-dent.conf: office has unknown keys other",
    "pi-dent-office: /p/pi-dent.conf: office.work has unknown keys p",
  ]);
  const same = resolveConfig({
    global: layerAt("/g/pi-dent.conf", { gone: 1 }),
    project: layer({ other: 1 }),
  });
  assert.deepEqual(same.diagnostics, [
    "pi-dent-office: /g/pi-dent.conf: office has unknown keys gone",
    "pi-dent-office: /p/pi-dent.conf: office has unknown keys other",
  ]);
});

test("within one layer: wrong values, unknown keys, no-longer-read keys, then kind keys", () => {
  const config = resolveConfig({
    project: layer({
      personal: { zz: 1, clientId: "bad" },
      work: { yy: 1, tenant: "bad" },
      scopes: ["x"],
      clientId: A,
      confirmWrites: "no",
      unknownOne: 1,
    }),
  });
  assert.deepEqual(config.diagnostics, [
    `pi-dent-office: /p/pi-dent.conf: office.work.tenant must be ${FORM_TENANT}`,
    "pi-dent-office: /p/pi-dent.conf: office.personal.clientId must be a UUID",
    "pi-dent-office: /p/pi-dent.conf: office.confirmWrites must be a boolean",
    "pi-dent-office: /p/pi-dent.conf: office has unknown keys unknownOne",
    "pi-dent-office: /p/pi-dent.conf: office.clientId is no longer read; use office.work.clientId and office.personal.clientId",
    "pi-dent-office: /p/pi-dent.conf: office.scopes is no longer read; use office.work.scopes",
    "pi-dent-office: /p/pi-dent.conf: office.work has unknown keys yy",
    "pi-dent-office: /p/pi-dent.conf: office.personal has unknown keys zz",
  ]);
});

test("environment order: a wrong-form variable before an old one", () => {
  const config = resolveConfig(
    {},
    { PI_DENT_OFFICE_TENANT: "common", PI_DENT_OFFICE_WORK_CLIENT_ID: "bad" },
  );
  assert.deepEqual(config.diagnostics, [
    "pi-dent-office: PI_DENT_OFFICE_WORK_CLIENT_ID must be a UUID",
    "pi-dent-office: PI_DENT_OFFICE_TENANT is no longer read; use PI_DENT_OFFICE_WORK_TENANT",
  ]);
});

test("consumers is not a work tenant, in the configuration or the environment", () => {
  const config = resolveConfig(
    { project: layer({ work: { tenant: "consumers" } }) },
    { PI_DENT_OFFICE_WORK_TENANT: "consumers" },
  );
  assert.equal(config.work.tenant, "organizations");
  assert.deepEqual(config.diagnostics, [
    `pi-dent-office: PI_DENT_OFFICE_WORK_TENANT must be ${FORM_TENANT}`,
    `pi-dent-office: /p/pi-dent.conf: office.work.tenant must be ${FORM_TENANT}`,
  ]);
});

test("office not an object in the project layer is that layer's only diagnostic", () => {
  const config = resolveConfig({
    global: layerAt("/g/pi-dent.conf", { work: { clientId: A } }),
    project: layer([1]),
  });
  assert.deepEqual(config.diagnostics, [
    "pi-dent-office: /p/pi-dent.conf: office must be an object",
  ]);
  const only = resolveConfig({
    global: layerAt("/g/pi-dent.conf", "x"),
    project: layer({ gone: 1 }),
  });
  assert.deepEqual(only.diagnostics, [
    "pi-dent-office: /p/pi-dent.conf: office has unknown keys gone",
  ]);
});

test("office.confirmWrites is a boolean, false by default", () => {
  assert.equal(resolveConfig({}).confirmWrites, false);
  assert.equal(resolveConfig({ project: layer({ confirmWrites: true }) }).confirmWrites, true);
});
