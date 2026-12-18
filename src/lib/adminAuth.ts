import { createHash, timingSafeEqual } from "crypto";

/**
 * Checks a submitted password against the ADMIN_PASSWORD env var.
 *
 * Fails closed: when ADMIN_PASSWORD is unset or empty, every password is rejected.
 * Compares SHA-256 digests with timingSafeEqual so the comparison time does not
 * depend on how much of the password matches or on its length.
 */
export function isAdminPassword(candidate: unknown): boolean {
  const expected = process.env.ADMIN_PASSWORD;
  if (!expected) {
    console.error(
      "[admin-auth] ADMIN_PASSWORD is not set; rejecting all admin logins. " +
        "Set ADMIN_PASSWORD in the server environment to enable admin access."
    );
    return false;
  }
  if (typeof candidate !== "string") return false;

  const given = createHash("sha256").update(candidate, "utf8").digest();
  const wanted = createHash("sha256").update(expected, "utf8").digest();
  return timingSafeEqual(given, wanted);
}
