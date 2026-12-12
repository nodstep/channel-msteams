/**
 * Is this request really from Microsoft Teams, for this company's bot?
 *
 * The Bot Framework signs a token for every request it delivers: a JWT in
 * the Authorization header, signed with one of the keys it publishes, for
 * the bot's own Microsoft App ID, naming the address replies go to. Nothing
 * in a request is believed before this passes.
 */
import { decodeProtectedHeader, importJWK, jwtVerify, type JWK } from 'jose';

const OPENID_CONFIGURATION = 'https://login.botframework.com/v1/.well-known/openidconfiguration';
const ISSUER = 'https://api.botframework.com';
/** The Bot Framework's id for Teams: a key must be endorsed for it. */
const CHANNEL = 'msteams';

/** Keys are fetched again after a day, as Microsoft asks. */
const KEYS_TTL_MS = 24 * 60 * 60 * 1000;
/** A key id not seen before makes the keys be fetched again, at most this often, so forged ids cannot make Nodstep fetch them on every request. */
const REFETCH_AFTER_MS = 5 * 60 * 1000;
/** Allowed difference between Microsoft's clock and this one. */
const CLOCK_TOLERANCE_SECONDS = 5 * 60;

type BotKey = JWK & { kid?: string; endorsements?: string[] };

/** The Bot Framework's published keys. Not about any company, so kept for the whole process. */
let keys: { list: BotKey[]; fetchedAt: number } | null = null;

/** Forget the fetched keys. For tests. */
export function forgetKeys(): void {
  keys = null;
}

async function json(url: string): Promise<unknown> {
  const res = await fetch(url, { signal: AbortSignal.timeout(10_000) });
  if (!res.ok) throw new Error('The Bot Framework\'s keys could not be fetched (' + res.status + ').');
  return res.json();
}

async function fetchKeys(): Promise<BotKey[]> {
  const config = (await json(OPENID_CONFIGURATION)) as { jwks_uri?: unknown };
  const uri = typeof config.jwks_uri === 'string' ? new URL(config.jwks_uri) : null;
  if (!uri || uri.protocol !== 'https:' || !(uri.hostname === 'login.botframework.com' || uri.hostname.endsWith('.botframework.com'))) {
    throw new Error('The Bot Framework named an unexpected address for its keys.');
  }
  const set = (await json(uri.href)) as { keys?: unknown };
  return Array.isArray(set.keys) ? (set.keys as BotKey[]) : [];
}

async function keyFor(kid: string, now: number): Promise<BotKey | undefined> {
  const stale = !keys || now - keys.fetchedAt > KEYS_TTL_MS;
  let found = stale ? undefined : keys!.list.find((k) => k.kid === kid);
  if (!found && (stale || now - keys!.fetchedAt > REFETCH_AFTER_MS)) {
    keys = { list: await fetchKeys(), fetchedAt: now };
    found = keys.list.find((k) => k.kid === kid);
  }
  return found;
}

export type DeliveryCheck = { ok: true } | { ok: false; reason: string };

/** Lower-cased, without a trailing slash, so the same address always compares equal. */
const sameAddress = (a: string, b: string): boolean => a.trim().replace(/\/+$/, '').toLowerCase() === b.trim().replace(/\/+$/, '').toLowerCase();

/**
 * Check the token the Bot Framework sent with a delivery: signed with one of
 * its keys endorsed for Teams, issued by it, for this App ID, still valid,
 * and naming the same reply address as the activity.
 */
export async function checkDelivery(
  headers: Record<string, string | string[] | undefined>,
  appId: string,
  activityServiceUrl: unknown,
  now: number = Date.now(),
): Promise<DeliveryCheck> {
  const header = headers['authorization'];
  const token = typeof header === 'string' && /^Bearer [A-Za-z0-9_\-.]{20,8000}$/.test(header) ? header.slice(7) : null;
  if (!token) return { ok: false, reason: 'not signed' };

  let kid: string | undefined;
  try {
    const protectedHeader = decodeProtectedHeader(token);
    if (protectedHeader.alg !== 'RS256') return { ok: false, reason: 'wrong algorithm' };
    kid = protectedHeader.kid;
  } catch {
    return { ok: false, reason: 'not signed' };
  }
  if (!kid) return { ok: false, reason: 'no key id' };

  const key = await keyFor(kid, now);
  if (!key) return { ok: false, reason: 'unknown key' };
  if (!Array.isArray(key.endorsements) || !key.endorsements.includes(CHANNEL)) return { ok: false, reason: 'key not endorsed for Teams' };

  let claims: Record<string, unknown>;
  try {
    const verified = await jwtVerify(token, await importJWK({ ...key, alg: 'RS256' }, 'RS256'), {
      issuer: ISSUER,
      audience: appId,
      algorithms: ['RS256'],
      clockTolerance: CLOCK_TOLERANCE_SECONDS,
      currentDate: new Date(now),
      requiredClaims: ['exp'],
    });
    claims = verified.payload as Record<string, unknown>;
  } catch (err) {
    const code = (err as { code?: string }).code;
    if (code === 'ERR_JWT_EXPIRED') return { ok: false, reason: 'too old' };
    if (code === 'ERR_JWT_CLAIM_VALIDATION_FAILED') return { ok: false, reason: 'not for this bot' };
    return { ok: false, reason: 'wrong signature' };
  }

  const claimed = claims['serviceurl'] ?? claims['serviceUrl'];
  if (typeof claimed !== 'string' || typeof activityServiceUrl !== 'string' || !sameAddress(claimed, activityServiceUrl)) {
    return { ok: false, reason: 'reply address does not match' };
  }
  return { ok: true };
}
