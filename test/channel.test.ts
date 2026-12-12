import { readFileSync } from 'node:fs';
import { exportJWK, generateKeyPair, SignJWT, type CryptoKey } from 'jose';
import { afterEach, beforeAll, beforeEach, describe, expect, it, vi } from 'vitest';
import type { Channel, ChatClick, HookResult } from '@nodstep/channel-sdk';
import msteams, { nodstepChat, teamsChat } from '../src/channel';
import { forgetTokens } from '../src/api';
import { forgetKeys } from '../src/verify';
import { VERSION } from '../src/version';

const TENANT = '11111111-2222-3333-4444-555555555555';
const APP = 'aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee';
const SERVICE = 'https://smba.trafficmanager.net/amer/' + TENANT + '/';
const PERSON = '29:1AbCdEfGhIjKlMnOpQrStUvWxYz';
const CHAT = 'a:1Xy-Zz_09.dotted';
const ITEM = '0f8fad5b-d9cb-469f-a165-70867728950e';

let privateKey: CryptoKey;
let otherKey: CryptoKey;
let jwks: Record<string, unknown>[];

beforeAll(async () => {
  const pair = await generateKeyPair('RS256', { extractable: true });
  const unendorsed = await generateKeyPair('RS256', { extractable: true });
  privateKey = pair.privateKey;
  otherKey = unendorsed.privateKey;
  jwks = [
    { ...(await exportJWK(pair.publicKey)), kid: 'teams', endorsements: ['msteams', 'webchat'] },
    { ...(await exportJWK(unendorsed.publicKey)), kid: 'webchat', endorsements: ['webchat'] },
  ];
});

type Call = { url: string; method: string; headers: Record<string, string>; body: string };
let calls: Call[];
/** What Teams' API answers, by method and path after the service URL. */
let teams: (method: string, path: string, body: unknown) => { status: number; body?: unknown };
let signIn: () => { status: number; body: unknown };

beforeEach(() => {
  forgetKeys();
  forgetTokens();
  calls = [];
  signIn = () => ({ status: 200, body: { access_token: 'bot-token', expires_in: 3600 } });
  teams = (method, path) => {
    if (method === 'POST' && path === 'v3/conversations') return { status: 201, body: { id: CHAT } };
    if (method === 'POST' && path.includes('/activities')) return { status: 201, body: { id: '1734000000999' } };
    if (method === 'PUT') return { status: 200, body: { id: '1' } };
    if (method === 'GET' && path.includes('/members/')) return { status: 200, body: { id: PERSON, name: 'Ada Lovelace', email: 'Ada@Example.com', userRole: 'user', tenantId: TENANT } };
    return { status: 404, body: { error: { code: 'NotFound' } } };
  };
  vi.stubGlobal('fetch', async (input: string | URL, init: RequestInit = {}) => {
    const url = String(input);
    const body = init.body === undefined ? '' : String(init.body);
    calls.push({ url, method: init.method ?? 'GET', headers: (init.headers ?? {}) as Record<string, string>, body });
    const json = (status: number, value: unknown) => new Response(value === undefined ? '' : JSON.stringify(value), { status, headers: { 'content-type': 'application/json' } });
    if (url === 'https://login.botframework.com/v1/.well-known/openidconfiguration') return json(200, { jwks_uri: 'https://login.botframework.com/v1/.well-known/keys' });
    if (url === 'https://login.botframework.com/v1/.well-known/keys') return json(200, { keys: jwks });
    if (url.startsWith('https://login.microsoftonline.com/')) {
      const answer = signIn();
      return json(answer.status, answer.body);
    }
    if (url.startsWith('https://smba.trafficmanager.net/teams/')) {
      const answer = teams(init.method ?? 'GET', url.slice('https://smba.trafficmanager.net/teams/'.length), body ? JSON.parse(body) : undefined);
      return json(answer.status, answer.body);
    }
    throw new Error('Unexpected fetch ' + url);
  });
});

afterEach(() => vi.unstubAllGlobals());

let settings: Record<string, string> | null;
const channel = (): Channel => msteams.create({ settings: () => settings, company: () => 'acme', appUrl: (p) => 'https://nodstep.example.com' + p });
beforeEach(() => {
  settings = { tenantId: TENANT, appId: APP, appPassword: 'pw', serviceUrl: '' };
});

async function token(overrides: { aud?: string; iss?: string; serviceurl?: string; exp?: number; key?: CryptoKey; kid?: string } = {}) {
  const now = Math.floor(Date.now() / 1000);
  return new SignJWT({ serviceurl: overrides.serviceurl ?? SERVICE })
    .setProtectedHeader({ alg: 'RS256', kid: overrides.kid ?? 'teams' })
    .setIssuer(overrides.iss ?? 'https://api.botframework.com')
    .setAudience(overrides.aud ?? APP)
    .setIssuedAt(now - 60)
    .setNotBefore(now - 60)
    .setExpirationTime(overrides.exp ?? now + 3600)
    .sign(overrides.key ?? privateKey);
}

function activity(extra: Record<string, unknown> = {}) {
  return {
    type: 'message',
    id: '1734000000123',
    channelId: 'msteams',
    serviceUrl: SERVICE,
    from: { id: PERSON, name: 'Ada', aadObjectId: 'x' },
    recipient: { id: '28:' + APP, name: 'Nodstep' },
    conversation: { id: CHAT, conversationType: 'personal', tenantId: TENANT },
    channelData: { tenant: { id: TENANT } },
    text: 'Order 20 boxes',
    textFormat: 'plain',
    attachments: [{ contentType: 'text/html', content: '<p>Order 20 boxes &amp; tape</p>' }],
    ...extra,
  };
}

async function deliver(body: unknown, auth?: string): Promise<HookResult> {
  return channel().hooks.messages!({ headers: { 'content-type': 'application/json', ...(auth === undefined ? { authorization: 'Bearer ' + (await token()) } : auth ? { authorization: auth } : {}) }, body: JSON.stringify(body) });
}

describe('the package', () => {
  it('names the same id and version everywhere', () => {
    const manifest = JSON.parse(readFileSync(new URL('../channel.json', import.meta.url), 'utf8'));
    const pkg = JSON.parse(readFileSync(new URL('../package.json', import.meta.url), 'utf8'));
    expect(manifest.id).toBe(msteams.id);
    expect(manifest.version).toBe(VERSION);
    expect(pkg.version).toBe(VERSION);
    expect(msteams.version).toBe(VERSION);
    expect(manifest.nodstep).toBe(pkg.devDependencies['@nodstep/channel-sdk'].match(/channel-sdk-(\d+\.\d+\.\d+)\.tgz$/)[1]);
  });

  it('keeps chat ids free of dots, and gets them back exactly', () => {
    for (const id of ['a:1.2.3', 'a:%2E.', '19:abc@thread.v2', 'plain']) {
      expect(nodstepChat(id)).not.toContain('.');
      expect(teamsChat(nodstepChat(id))).toBe(id);
    }
  });

  it('describes its settings page with the messaging endpoint to copy', () => {
    const setup = channel().setup({ connected: false, publicAddress: true });
    expect(setup.needsPublicAddress).toBe(true);
    expect(setup.fields.map((f) => f.key)).toEqual(['tenantId', 'appId', 'appPassword', 'serviceUrl']);
    expect(setup.fields.find((f) => f.key === 'appPassword')!.secret).toBe(true);
    expect(setup.steps.some((s) => s.copy?.value === 'https://nodstep.example.com/api/channels/msteams/hooks/messages')).toBe(true);
  });

  it('names the connected tenant as its workspace', () => {
    expect(channel().workspace()).toEqual({ id: TENANT, name: 'Microsoft 365 tenant ' + TENANT });
    settings = null;
    expect(channel().workspace()).toBeNull();
  });
});

describe('deliveries', () => {
  it('keeps a message a person typed in their one-to-one chat', async () => {
    const result = await deliver(activity());
    expect(result).toMatchObject({ reply: '' });
    const queue = (result as { queue: { eventId: string; payload: unknown }[] }).queue;
    expect(queue).toHaveLength(1);
    expect(queue[0]!.eventId).toMatch(/^[0-9a-f]{64}$/);
    // Only the message itself is kept.
    expect(JSON.stringify(queue[0]!.payload)).not.toMatch(/serviceUrl|channelData|aadObjectId|recipient/);
    const inbound = channel().message(queue[0]!.payload);
    expect(inbound).toEqual({ person: PERSON, conversation: nodstepChat(CHAT), message: '1734000000123', thread: null, text: 'Order 20 boxes & tape' });
    // The worker reads the kept payload again, and gets the same.
    expect(channel().message(JSON.parse(JSON.stringify(queue[0]!.payload)))).toEqual(inbound);
  });

  it('gives the same id for the same delivery sent again', async () => {
    const a = (await deliver(activity())) as { queue: { eventId: string }[] };
    const b = (await deliver(activity())) as { queue: { eventId: string }[] };
    expect(a.queue[0]!.eventId).toBe(b.queue[0]!.eventId);
  });

  it('takes a reply to a message as being in its thread', async () => {
    const result = (await deliver(
      activity({ attachments: [{ contentType: 'text/html', content: '<blockquote itemscope="" itemtype="http://schema.skype.com/Reply" itemid="1734000000999"><p>Which supplier?</p></blockquote><p>Acme</p>' }] }),
    )) as { queue: { payload: unknown }[] };
    expect(channel().message(result.queue[0]!.payload)).toMatchObject({ thread: '1734000000999', text: 'Acme' });
  });

  it.each([
    ['no token', ''],
    ['not a bearer token', 'Basic abc'],
  ])('refuses a delivery with %s', async (_name, auth) => {
    expect(await deliver(activity(), auth)).toMatchObject({ refused: 'not signed' });
  });

  it('refuses a token for another bot, from another issuer, expired, or for another reply address', async () => {
    const bearer = async (o: Parameters<typeof token>[0]) => 'Bearer ' + (await token(o));
    expect(await deliver(activity(), await bearer({ aud: 'ffffffff-bbbb-cccc-dddd-eeeeeeeeeeee' }))).toMatchObject({ refused: 'not for this bot' });
    expect(await deliver(activity(), await bearer({ iss: 'https://sts.windows.net/x/' }))).toMatchObject({ refused: 'not for this bot' });
    expect(await deliver(activity(), await bearer({ exp: Math.floor(Date.now() / 1000) - 3600 }))).toMatchObject({ refused: 'too old' });
    expect(await deliver(activity(), await bearer({ serviceurl: 'https://evil.example/' }))).toMatchObject({ refused: 'reply address does not match' });
  });

  it('refuses a token signed by another key, or by a key not endorsed for Teams', async () => {
    expect(await deliver(activity(), 'Bearer ' + (await token({ key: otherKey })))).toMatchObject({ refused: 'wrong signature' });
    expect(await deliver(activity(), 'Bearer ' + (await token({ key: otherKey, kid: 'webchat' })))).toMatchObject({ refused: 'key not endorsed for Teams' });
    expect(await deliver(activity(), 'Bearer ' + (await token({ kid: 'nobody' })))).toMatchObject({ refused: 'unknown key' });
  });

  it('fetches the keys once, not for every delivery', async () => {
    await deliver(activity());
    await deliver(activity());
    expect(calls.filter((c) => c.url.endsWith('/keys'))).toHaveLength(1);
  });

  it('refuses a delivery from another tenant', async () => {
    const other = activity({ conversation: { id: CHAT, conversationType: 'personal', tenantId: '99999999-2222-3333-4444-555555555555' }, channelData: {} });
    expect(await deliver(other)).toMatchObject({ refused: 'another tenant' });
  });

  it('refuses everything while not connected', async () => {
    settings = null;
    expect(await deliver(activity())).toMatchObject({ refused: 'not connected' });
  });

  it.each([
    ['a group chat', { conversation: { id: CHAT, conversationType: 'groupChat', tenantId: TENANT } }],
    ['a channel', { conversation: { id: '19:x@thread.tacv2', conversationType: 'channel', tenantId: TENANT } }],
    ['a bot', { from: { id: '28:other-bot' } }],
    ['an edit', { type: 'messageUpdate' }],
    ['the bot being added', { type: 'conversationUpdate', membersAdded: [{ id: PERSON }] }],
    ['a picture only', { text: '', attachments: [{ contentType: 'image/*', contentUrl: 'https://x' }] }],
    ['another chat app', { channelId: 'webchat' }],
  ])('keeps nothing from %s', async (_name, extra) => {
    const result = await deliver(activity(extra));
    expect(result).toEqual({ reply: '' });
  });

  it('turns a click on Approve into a click, carrying the lines to show again', async () => {
    const lines = ['Approve PO 7?', { bold: 'Total: 100' }];
    const result = await deliver(activity({ text: undefined, attachments: undefined, replyToId: '1734000000999', value: { nodstep: 'approve', itemId: ITEM, lines } }));
    expect(result).toEqual({
      reply: '',
      click: { person: PERSON, action: 'approve', itemId: ITEM, conversation: nodstepChat(CHAT), message: '1734000000999', thread: null, context: { lines } },
    });
  });

  it('ignores a click on a card that is not Nodstep\'s', async () => {
    expect(await deliver(activity({ replyToId: '1', value: { something: 'else' } }))).toEqual({ reply: '' });
    expect(await deliver(activity({ replyToId: '1', value: { nodstep: 'delete', itemId: ITEM } }))).toEqual({ reply: '' });
  });
});

describe('sending', () => {
  const teamsCalls = () => calls.filter((c) => c.url.startsWith('https://smba.'));

  it('posts to a person in their one-to-one chat', async () => {
    const place = await channel().send({ person: PERSON }, { lines: ['Hello *there*', { bold: 'Job 4' }] });
    expect(place).toEqual({ conversation: nodstepChat(CHAT), message: '1734000000999' });
    const [start, post] = teamsCalls();
    expect(start!.url).toBe('https://smba.trafficmanager.net/teams/v3/conversations');
    expect(JSON.parse(start!.body)).toMatchObject({ bot: { id: '28:' + APP }, members: [{ id: PERSON }], tenantId: TENANT, isGroup: false });
    expect(post!.url).toBe('https://smba.trafficmanager.net/teams/v3/conversations/' + encodeURIComponent(CHAT) + '/activities');
    expect(post!.headers.authorization).toBe('Bearer bot-token');
    expect(JSON.parse(post!.body)).toEqual({ type: 'message', textFormat: 'xml', text: 'Hello &#42;there&#42;<br><b>Job 4</b>' });
  });

  it('signs in once, and keeps the token', async () => {
    await channel().send({ person: PERSON }, { lines: ['a'] });
    await channel().send({ person: PERSON }, { lines: ['b'] });
    expect(calls.filter((c) => c.url.startsWith('https://login.microsoftonline.com/'))).toHaveLength(1);
  });

  it('replies after a message in the thread asked for', async () => {
    await channel().send({ conversation: nodstepChat(CHAT), thread: '1734000000123' }, { lines: ['Started job 4.'] });
    const [post] = teamsCalls();
    expect(post!.url).toBe('https://smba.trafficmanager.net/teams/v3/conversations/' + encodeURIComponent(CHAT) + '/activities/1734000000123');
    expect(JSON.parse(post!.body).replyToId).toBe('1734000000123');
  });

  it('adds Approve and Reject buttons to an approval', async () => {
    await channel().send({ person: PERSON }, { lines: ['Approve PO 7?'], asks: { itemId: ITEM, buttons: true } });
    const body = JSON.parse(teamsCalls()[1]!.body);
    const card = body.attachments[0];
    expect(card.contentType).toBe('application/vnd.microsoft.card.adaptive');
    expect(card.content.actions.map((a: { title: string; data: unknown }) => [a.title, a.data])).toEqual([
      ['Approve', { nodstep: 'approve', itemId: ITEM, lines: ['Approve PO 7?'] }],
      ['Reject', { nodstep: 'reject', itemId: ITEM, lines: ['Approve PO 7?'] }],
    ]);
  });

  it('adds no buttons to an approval decided in Nodstep', async () => {
    await channel().send({ person: PERSON }, { lines: ['Decide in Nodstep'], asks: { itemId: ITEM, buttons: false } });
    expect(JSON.parse(teamsCalls()[1]!.body).attachments).toBeUndefined();
  });

  it('refuses files before posting anything', async () => {
    await expect(channel().send({ person: PERSON }, { lines: ['Here'], files: [{ filename: 'a.pdf', contentType: 'application/pdf', content: new Uint8Array([1]) }] })).rejects.toThrow(/email/);
    expect(calls).toHaveLength(0);
  });

  it('throws, without the token, when Teams refuses', async () => {
    teams = () => ({ status: 403, body: { error: { code: 'BotDisabledByAdmin' } } });
    const failure = channel().send({ conversation: nodstepChat(CHAT) }, { lines: ['x'] });
    await expect(failure).rejects.toThrow(/Channels in the Azure Bot/);
    await expect(failure).rejects.not.toThrow(/bot-token|pw/);
  });

  it('replaces the buttons with the outcome, keeping what the message said', async () => {
    const click: ChatClick = { person: PERSON, action: 'approve', itemId: ITEM, conversation: nodstepChat(CHAT), message: '1734000000999', thread: null, context: { lines: ['Approve <PO> 7?'] } };
    await channel().closeButtons(click, 'You approved this.');
    const [put] = teamsCalls();
    expect(put!.method).toBe('PUT');
    expect(put!.url).toBe('https://smba.trafficmanager.net/teams/v3/conversations/' + encodeURIComponent(CHAT) + '/activities/1734000000999');
    expect(JSON.parse(put!.body)).toEqual({ type: 'message', textFormat: 'xml', id: '1734000000999', text: 'Approve &#60;PO&#62; 7&#63;<br><br><b>You approved this.</b>', attachments: [] });
  });

  it('uses only a service URL of Microsoft\'s', async () => {
    settings = { ...settings!, serviceUrl: 'https://evil.example/teams/' };
    await expect(channel().send({ person: PERSON }, { lines: ['x'] })).rejects.toThrow(/service URL/);
    expect(calls).toHaveLength(0);
  });
});

describe('people', () => {
  it('gives a member\'s name and address, lower-cased', async () => {
    expect(await channel().person(PERSON)).toEqual({ name: 'Ada Lovelace', email: 'ada@example.com' });
  });

  it('gives no address for a guest', async () => {
    teams = (method, path) =>
      method === 'GET' ? { status: 200, body: { name: 'Guest', email: 'guest@other.example', userRole: 'guest', tenantId: TENANT } } : { status: 201, body: { id: CHAT } };
    expect(await channel().person(PERSON)).toEqual({ name: 'Guest', email: null });
  });

  it('gives no address when Teams has none', async () => {
    teams = (method) => (method === 'GET' ? { status: 200, body: { name: 'No Mail', userRole: 'user', tenantId: TENANT } } : { status: 201, body: { id: CHAT } });
    expect(await channel().person(PERSON)).toEqual({ name: 'No Mail', email: null });
  });

  it('says why, when Teams will not describe the account', async () => {
    teams = () => ({ status: 404, body: { error: { code: 'NotFound' } } });
    const person = await channel().person(PERSON);
    expect(person).toMatchObject({ name: PERSON, email: null });
    expect(person.emailProblem).toMatch(/not have added the Nodstep app/);
  });
});

describe('testing settings', () => {
  it('asks for IDs as Azure shows them', async () => {
    expect(await channel().test({ tenantId: 'contoso.com', appId: APP, appPassword: 'pw', serviceUrl: '' })).toMatchObject({ ok: false, error: expect.stringMatching(/Tenant ID/) });
    expect(await channel().test({ tenantId: TENANT, appId: 'nope', appPassword: 'pw', serviceUrl: '' })).toMatchObject({ ok: false, error: expect.stringMatching(/App ID/) });
    expect(await channel().test({ tenantId: TENANT, appId: APP, appPassword: '', serviceUrl: '' })).toMatchObject({ ok: false, error: expect.stringMatching(/secret/) });
    expect(await channel().test({ tenantId: TENANT, appId: APP, appPassword: 'pw', serviceUrl: 'http://smba.trafficmanager.net/teams/' })).toMatchObject({ ok: false });
    expect(calls).toHaveLength(0);
  });

  it('says what Microsoft refused', async () => {
    signIn = () => ({ status: 401, body: { error: 'invalid_client', error_codes: [7000215], error_description: 'AADSTS7000215: Invalid client secret provided.' } });
    expect(await channel().test({ tenantId: TENANT, appId: APP, appPassword: 'wrong', serviceUrl: '' })).toEqual({ ok: false, error: expect.stringMatching(/Value, not its Secret ID/) });
    signIn = () => ({ status: 400, body: { error_codes: [700016] } });
    expect(await channel().test({ tenantId: TENANT, appId: APP, appPassword: 'pw', serviceUrl: '' })).toEqual({ ok: false, error: expect.stringMatching(/Single Tenant/) });
  });

  it('connects the tenant once Microsoft signs the bot in', async () => {
    const result = await channel().test({ tenantId: ' ' + TENANT.toUpperCase() + ' ', appId: APP, appPassword: 'pw', serviceUrl: '' });
    expect(result).toMatchObject({ ok: true, workspace: { id: TENANT } });
    const form = new URLSearchParams(calls[0]!.body);
    expect(calls[0]!.url).toBe('https://login.microsoftonline.com/' + TENANT + '/oauth2/v2.0/token');
    expect(form.get('scope')).toBe('https://api.botframework.com/.default');
  });
});
