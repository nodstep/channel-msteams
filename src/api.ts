/**
 * The parts of Microsoft's APIs the channel uses: a token for the bot from
 * Microsoft Entra ID, and the Bot Framework's REST API for Teams to start a
 * one-to-one chat, post and change messages, and describe a person.
 *
 * Errors are said in words an admin can act on, and never hold a token, a
 * secret or what a message said.
 */
import { createHash } from 'node:crypto';

/** Something Microsoft refused or could not do, said for an admin. */
export class TeamsError extends Error {
  constructor(
    message: string,
    readonly status?: number,
  ) {
    super(message);
    this.name = 'TeamsError';
  }
}

/** The settings the channel works with, read from Nodstep's on every use. */
export interface Config {
  tenantId: string;
  appId: string;
  appPassword: string;
  serviceUrl: string;
}

/** Where Teams accepts the bot's messages in Microsoft's public cloud, wherever the tenant is. */
export const DEFAULT_SERVICE_URL = 'https://smba.trafficmanager.net/teams/';

/** Microsoft's addresses for the Bot Framework's Teams API. The bot's token is sent to no other. */
const SERVICE_HOSTS = /(^|\.)(trafficmanager\.net|teams\.microsoft\.com)$/;

/** A service URL as the API is called at: https, Microsoft's, ending in a slash. Null when it is none of those. */
export function serviceUrlOf(value: string | undefined): string | null {
  const text = (value ?? '').trim() || DEFAULT_SERVICE_URL;
  let url: URL;
  try {
    url = new URL(text);
  } catch {
    return null;
  }
  if (url.protocol !== 'https:' || url.username || url.password || url.search || url.hash || !SERVICE_HOSTS.test(url.hostname)) return null;
  return url.origin + (url.pathname.endsWith('/') ? url.pathname : url.pathname + '/');
}

const TIMEOUT_MS = 15_000;

/** Tokens, kept per company and per bot. The secret's hash is in the key, so a new secret gets a new token. */
const tokens = new Map<string, { token: string; expires: number }>();

/** Forget every token. For tests. */
export function forgetTokens(): void {
  tokens.clear();
}

/** Microsoft Entra ID's reason for refusing the bot's sign-in, said for an admin. */
function signInError(code: string | undefined): string {
  switch (code) {
    case '7000215':
      return 'Microsoft did not accept the client secret. Copy the secret\'s Value, not its Secret ID.';
    case '7000222':
      return 'The client secret has expired. Add a new one under Manage Password in the Azure Bot, and save it here.';
    case '700016':
      return 'No app with this Microsoft App ID is in this tenant. Check both IDs, and that the Azure Bot is Single Tenant.';
    case '90002':
    case '90023':
      return 'Microsoft does not know this tenant ID. Copy the App Tenant ID from the Azure Bot\'s Configuration.';
    default:
      return 'Microsoft refused to sign the bot in' + (code ? ' (AADSTS' + code + ').' : '.');
  }
}

/** Ask Microsoft Entra ID for a token for the bot, by its App ID and client secret. */
export async function signIn(config: Pick<Config, 'tenantId' | 'appId' | 'appPassword'>): Promise<{ token: string; expiresIn: number }> {
  let res: Response;
  try {
    res = await fetch('https://login.microsoftonline.com/' + encodeURIComponent(config.tenantId) + '/oauth2/v2.0/token', {
      method: 'POST',
      headers: { 'content-type': 'application/x-www-form-urlencoded' },
      body: new URLSearchParams({ grant_type: 'client_credentials', client_id: config.appId, client_secret: config.appPassword, scope: 'https://api.botframework.com/.default' }),
      signal: AbortSignal.timeout(TIMEOUT_MS),
    });
  } catch {
    throw new TeamsError('Microsoft could not be reached to sign the bot in.');
  }
  const body = (await res.json().catch(() => ({}))) as { access_token?: unknown; expires_in?: unknown; error_codes?: unknown; error_description?: unknown };
  if (!res.ok || typeof body.access_token !== 'string') {
    const code = Array.isArray(body.error_codes) ? String(body.error_codes[0]) : /AADSTS(\d+)/.exec(String(body.error_description ?? ''))?.[1];
    throw new TeamsError(signInError(code), res.status);
  }
  return { token: body.access_token, expiresIn: Number(body.expires_in) || 3600 };
}

async function token(company: string, config: Config): Promise<string> {
  const key = [company, config.tenantId, config.appId, createHash('sha256').update(config.appPassword).digest('hex').slice(0, 16)].join('|');
  const kept = tokens.get(key);
  if (kept && kept.expires > Date.now()) return kept.token;
  const fresh = await signIn(config);
  // Renewed five minutes before Microsoft would refuse it.
  tokens.set(key, { token: fresh.token, expires: Date.now() + (fresh.expiresIn - 300) * 1000 });
  return fresh.token;
}

/** What the Bot Framework's error answer says, as words for an admin. */
function apiError(status: number, code: string | undefined, what: string): TeamsError {
  if (status === 401 || status === 403) {
    return new TeamsError('Microsoft Teams refused the bot (' + status + '). Check that Microsoft Teams is added under Channels in the Azure Bot.', status);
  }
  if (status === 404) return new TeamsError('Microsoft Teams does not know ' + what + '. The person may not have added the Nodstep app in Teams.', status);
  if (status === 429) return new TeamsError('Microsoft Teams asked Nodstep to slow down. Try again in a minute.', status);
  return new TeamsError('Microsoft Teams answered ' + status + (code ? ' (' + code + ')' : '') + '.', status);
}

/** One call to the Bot Framework's API for Teams. */
async function call<T>(company: string, config: Config, method: 'GET' | 'POST' | 'PUT', path: string, body: unknown, what: string): Promise<T> {
  const bearer = await token(company, config);
  let res: Response;
  try {
    res = await fetch(config.serviceUrl + path, {
      method,
      headers: { authorization: 'Bearer ' + bearer, ...(body === undefined ? {} : { 'content-type': 'application/json' }) },
      ...(body === undefined ? {} : { body: JSON.stringify(body) }),
      signal: AbortSignal.timeout(TIMEOUT_MS),
    });
  } catch {
    throw new TeamsError('Microsoft Teams could not be reached.');
  }
  const text = await res.text();
  let answer: unknown = null;
  try {
    answer = text ? JSON.parse(text) : null;
  } catch {
    // Not JSON: nothing in it is needed.
  }
  if (!res.ok) {
    const code = (answer as { error?: { code?: unknown } } | null)?.error?.code;
    throw apiError(res.status, typeof code === 'string' ? code.slice(0, 60) : undefined, what);
  }
  return answer as T;
}

const conversationPath = (conversation: string) => 'v3/conversations/' + encodeURIComponent(conversation);

/** The bot's one-to-one chat with a person: started if there is none, the same one if there is. */
export async function personalChat(company: string, config: Config, person: string): Promise<string> {
  const answer = await call<{ id?: unknown }>(
    company,
    config,
    'POST',
    'v3/conversations',
    { bot: { id: '28:' + config.appId }, members: [{ id: person }], channelData: { tenant: { id: config.tenantId } }, tenantId: config.tenantId, isGroup: false },
    'this person',
  );
  if (typeof answer?.id !== 'string' || !answer.id) throw new TeamsError('Microsoft Teams did not start a chat with this person.');
  return answer.id;
}

export interface Activity {
  type: 'message';
  textFormat: 'xml';
  text: string;
  replyToId?: string;
  attachments?: { contentType: string; content: unknown }[];
}

/** Post a message in a chat, after `replyTo` if given. Returns the message's id. */
export async function postMessage(company: string, config: Config, conversation: string, activity: Activity, replyTo?: string): Promise<string> {
  const path = conversationPath(conversation) + '/activities' + (replyTo ? '/' + encodeURIComponent(replyTo) : '');
  const answer = await call<{ id?: unknown }>(company, config, 'POST', path, replyTo ? { ...activity, replyToId: replyTo } : activity, 'this chat');
  if (typeof answer?.id !== 'string' || !answer.id) throw new TeamsError('Microsoft Teams did not say where the message went.');
  return answer.id;
}

/** Replace a message the bot posted. */
export async function updateMessage(company: string, config: Config, conversation: string, message: string, activity: Activity): Promise<void> {
  await call(company, config, 'PUT', conversationPath(conversation) + '/activities/' + encodeURIComponent(message), { ...activity, id: message }, 'this message');
}

/** A member of a chat, as Teams describes them. */
export interface Member {
  id?: string;
  name?: string;
  givenName?: string;
  surname?: string;
  email?: string;
  userPrincipalName?: string;
  userRole?: string;
  tenantId?: string;
}

export async function member(company: string, config: Config, conversation: string, person: string): Promise<Member> {
  return (await call<Member | null>(company, config, 'GET', conversationPath(conversation) + '/members/' + encodeURIComponent(person), undefined, 'this person')) ?? {};
}
