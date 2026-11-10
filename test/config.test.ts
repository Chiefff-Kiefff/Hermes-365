import { describe, expect, it } from "vitest";
import { clientScope, loadConfig } from "../src/config.js";
import { itemPath } from "../src/tools/files.js";

const base = {
  PUBLIC_BASE_URL: "https://hermes.contoso.com/",
  ENTRA_TENANT_ID: "11111111-1111-4111-8111-111111111111",
  ENTRA_CLIENT_ID: "abc",
  ENTRA_CLIENT_SECRET: "s",
};

describe("config", () => {
  it("single-tenant defaults", () => {
    const c = loadConfig(base);
    expect(c.resourceUrl).toBe("https://hermes.contoso.com/mcp");
    expect(c.entra.multiTenant).toBe(false);
    expect(c.entra.allowedTenants).toEqual(["11111111-1111-4111-8111-111111111111"]);
    expect(c.entra.audiences).toEqual(["abc", "api://abc"]);
    expect(c.entra.jwksUri).toBe("https://login.microsoftonline.com/11111111-1111-4111-8111-111111111111/discovery/v2.0/keys");
    expect(clientScope(c)).toBe("api://abc/access_as_user");
  });

  it("custom App ID URI drives the client scope", () => {
    const c = loadConfig({ ...base, ENTRA_AUDIENCES: "abc,https://hermes.contoso.com" });
    expect(clientScope(c)).toBe("https://hermes.contoso.com/access_as_user");
  });

  it("multi-tenant requires an explicit allow-list", () => {
    expect(() => loadConfig({ ...base, ENTRA_TENANT_ID: "organizations" })).toThrow(/ENTRA_ALLOWED_TENANTS/);
    const c = loadConfig({ ...base, ENTRA_TENANT_ID: "organizations", ENTRA_ALLOWED_TENANTS: "*" });
    expect(c.entra.multiTenant).toBe(true);
    expect(c.entra.jwksUri).toContain("/common/");
  });

  it("rejects bad tenant values and missing credentials", () => {
    expect(() => loadConfig({ ...base, ENTRA_TENANT_ID: "contoso.com" })).toThrow(/GUID/);
    expect(() => loadConfig({ ...base, ENTRA_CLIENT_SECRET: undefined })).toThrow(/ENTRA_CLIENT_SECRET/);
    expect(() => loadConfig({ ...base, ENTRA_ALLOWED_TENANTS: "22222222-2222-4222-8222-222222222222" })).toThrow();
  });
});

describe("itemPath", () => {
  it("builds Graph drive paths", () => {
    expect(itemPath({})).toBe("/me/drive/root");
    expect(itemPath({ path: "/Docs/A B.docx" })).toBe("/me/drive/root:/Docs/A%20B.docx");
    expect(itemPath({ path: "Docs" }, "/children")).toBe("/me/drive/root:/Docs:/children");
    expect(itemPath({}, "/children")).toBe("/me/drive/root/children");
    expect(itemPath({ driveId: "d1", itemId: "i/1" })).toBe("/drives/d1/items/i%2F1");
    expect(itemPath({ url: "https://contoso.sharepoint.com/x?y=1" })).toMatch(/^\/shares\/u!aHR0cHM6Ly9jb250b3NvLnNoYXJlcG9pbnQuY29tL3g_eT0x\/driveItem$/);
  });
});
