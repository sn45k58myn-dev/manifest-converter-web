// Decode the email wrappers locally. Never store or log report access links.
export function resolveManifestLink(value) {
  let url;
  try { url = new URL(String(value).trim()); } catch { throw new Error("Paste the complete link copied from the email’s locally link."); }
  for (let depth = 0; depth < 4; depth += 1) {
    if (url.protocol !== "https:" || url.username || url.password) throw new Error("Use an HTTPS report link from the Bringg email.");
    if (url.hostname.endsWith(".safelinks.protection.outlook.com")) {
      const inner = url.searchParams.get("url");
      if (!inner) throw new Error("This Outlook link is incomplete. Copy the locally link again.");
      try { url = new URL(inner); } catch { throw new Error("This Outlook link is incomplete. Copy it again."); }
      continue;
    }
    if (url.hostname === "mandrillapp.com") {
      try {
        const encoded = url.searchParams.get("p").replaceAll("-", "+").replaceAll("_", "/");
        const payload = JSON.parse(atob(encoded));
        const inner = typeof payload.p === "string" ? JSON.parse(payload.p) : payload.p;
        url = new URL(inner.url);
      } catch { throw new Error("This email link is incomplete. Copy the entire locally link again."); }
      continue;
    }
    if (url.hostname === "eu2-api.bringg.com" && /^\/analytics-service\/v1\/public\/scheduled-report-executions\/[a-z0-9-]+\/download$/.test(url.pathname)) return url.href;
    throw new Error("Use the locally download link from the Bringg report email.");
  }
  throw new Error("This email link could not be read. Copy the locally link again.");
}

export async function fetchManifestLink(value, fetcher = fetch) {
  const url = resolveManifestLink(value);
  const response = await fetcher(url, {
    mode: "cors", credentials: "omit", referrerPolicy: "no-referrer",
    signal: AbortSignal.timeout(30000)
  });
  if (!response.ok) throw new Error("The report link has expired or is unavailable. Try the latest report email, or download the CSV instead.");
  const text = await response.text();
  if (/^\s*(?:<!doctype html|<html)/i.test(text)) throw new Error("The link returned a web page instead of a CSV. Use the locally link from the email.");
  return text;
}
