import { describe, expect, test, vi } from "vitest";
import { fetchManifestLink, resolveManifestLink } from "../src/link.js";

const direct = "https://eu2-api.bringg.com/analytics-service/v1/public/scheduled-report-executions/11111111-1111-1111-1111-111111111111/download";
const tracked = `https://mandrillapp.com/track/click/test?p=${encodeURIComponent(btoa(JSON.stringify({p:JSON.stringify({url:direct})})))}`;
const safe = `https://eur03.safelinks.protection.outlook.com/?url=${encodeURIComponent(tracked)}`;

describe("email report links", () => {
  test("accepts direct, Mandrill and Outlook wrapped Bringg links", () => {
    for (const url of [direct, tracked, safe]) expect(resolveManifestLink(url)).toBe(direct);
  });
  test("rejects incomplete links, other sites and unsafe protocols", () => {
    for (const url of ["not a link", "https://mandrillapp.com/?p=broken", "https://eur03.safelinks.protection.outlook.com/", "https://example.com/report.csv", "javascript:alert(1)", direct.replace("https:","http:"), direct.replace("eu2-api.bringg.com", "eu2-api.bringg.com.example.com"), direct.replace("https://", "https://user:password@")]) expect(() => resolveManifestLink(url)).toThrow();
  });
  test("loads CSV without sending credentials or referrer", async () => {
    const fetcher = vi.fn().mockResolvedValue({ok:true,text:async () => "a,b\n1,2"});
    expect(await fetchManifestLink(safe, fetcher)).toBe("a,b\n1,2");
    expect(fetcher).toHaveBeenCalledWith(direct, expect.objectContaining({mode:"cors",credentials:"omit",referrerPolicy:"no-referrer"}));
  });
  test("reports expired links and rejects login HTML", async () => {
    await expect(fetchManifestLink(direct, async () => ({ok:false}))).rejects.toThrow("expired");
    await expect(fetchManifestLink(direct, async () => ({ok:true,text:async () => "<!doctype html><html>Login"}))).rejects.toThrow("web page");
  });
  test("lets browser network restrictions reach the fallback handler", async () => {
    await expect(fetchManifestLink(direct, async () => { throw new TypeError("Failed to fetch"); })).rejects.toThrow(TypeError);
  });
});
