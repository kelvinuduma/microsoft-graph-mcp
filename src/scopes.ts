import { Config } from "./config.js";

/**
 * Delegated scopes, aligned to the implemented tools (least privilege).
 * Send-capable scopes are requested only when outbound tools are enabled.
 * Note: Entra access tokens carry every scope the user has ever consented to
 * for the app, so this is not a hard boundary if Mail.Send was consented
 * earlier. The tool gating is the control; for a hard boundary use an app
 * registration that has never been granted Mail.Send.
 */
export function scopesFor(cfg: Config): string[] {
  const scopes = [
    "User.Read",
    "Mail.ReadWrite",
    "Calendars.ReadWrite",
    "Files.ReadWrite",
  ];
  if (!cfg.isConsumer) {
    scopes.push(
      "Sites.Read.All",
      cfg.enableOutbound ? "Chat.ReadWrite" : "Chat.Read",
    );
  }
  if (cfg.enableOutbound) scopes.push("Mail.Send");
  return scopes;
}

/**
 * Extracts the granted delegated scopes (`scp` claim) from a JWT access token
 * without logging or returning the token itself. Returns null for opaque or
 * malformed tokens (e.g. some personal Microsoft consumer tokens).
 */
export function decodeJwtScopes(token: string): string[] | null {
  if (typeof token !== "string") return null;
  const parts = token.split(".");
  if (parts.length !== 3 || !parts[1]) return null;
  try {
    const payload = JSON.parse(
      Buffer.from(parts[1], "base64url").toString("utf8"),
    );
    if (typeof payload?.scp !== "string") return null;
    return payload.scp
      .split(/\s+/)
      .map((s: string) => s.trim())
      .filter(Boolean);
  } catch {
    return null;
  }
}
