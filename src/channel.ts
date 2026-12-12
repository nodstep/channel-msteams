/**
 * Microsoft Teams as a Nodstep chat channel: a bot people chat with one to
 * one, told about those messages and about clicks on its buttons, and
 * nothing more. It cannot read teams, channels or group chats.
 *
 * Settings: tenantId (the one Microsoft 365 tenant whose people are
 * accepted), appId and appPassword (the Azure Bot's Microsoft App ID and
 * client secret), and serviceUrl (where Teams takes the bot's messages;
 * Microsoft's global address when empty).
 *
 * Imports nothing from Nodstep but the channel interface.
 */
import { createHash } from 'node:crypto';
import type { Channel, ChannelContext, ChannelModule, ChatClick, ChatContent, ChatInbound, ChatPerson, ChatTarget, HookResult } from '@nodstep/channel-sdk';
import { DEFAULT_SERVICE_URL, member, personalChat, postMessage, serviceUrlOf, signIn, TeamsError, updateMessage, type Activity, type Config } from './api';
import { approvalCard, clickOf, linesOf } from './cards';
import { quotedMessage, render, typedText } from './text';
import { checkDelivery } from './verify';
import { VERSION } from './version';

export const ID = 'msteams';
const HOOK = '/api/channels/' + ID + '/hooks/messages';

const GUID = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/;
const EMAIL = /^[^\s@]{1,64}@[^\s@]{1,255}$/;
/** Teams' ids for people, chats and messages: nothing else is taken from a delivery. */
const TEAMS_ID = /^[A-Za-z0-9:_@;=+/\-.]{1,400}$/;

/**
 * Teams' chat ids, as Nodstep keeps them: a chat id may not contain a dot,
 * as Nodstep joins it with a message id by one. Undone exactly by `teamsChat`.
 */
export const nodstepChat = (id: string): string => id.replace(/[%.]/g, (c) => (c === '%' ? '%25' : '%2E'));
export const teamsChat = (id: string): string => id.replace(/%(25|2E)/g, (m) => (m === '%25' ? '%' : '.'));

/** What Nodstep keeps of a message, for the worker: the message itself, nothing else of the delivery. */
interface Kept {
  type: 'message';
  id: string;
  conversation: { id: string; conversationType: string };
  from: { id: string };
  text: string;
  html: string | null;
}

const str = (value: unknown): value is string => typeof value === 'string';
const obj = (value: unknown): Record<string, unknown> => (typeof value === 'object' && value !== null ? (value as Record<string, unknown>) : {});

/** The HTML of what the person typed, which Teams sends as an attachment beside the text. */
function htmlOf(activity: Record<string, unknown>): string | null {
  const attachments = Array.isArray(activity.attachments) ? activity.attachments : [];
  const html = attachments.map(obj).find((a) => a.contentType === 'text/html' && str(a.content));
  return html ? (html.content as string) : null;
}

/** Only a message a person typed to the bot in their one-to-one chat with it; anything else is null. */
function keep(activity: Record<string, unknown>): Kept | null {
  const conversation = obj(activity.conversation);
  const from = obj(activity.from);
  if (activity.type !== 'message' || activity.value !== undefined) return null;
  if (conversation.conversationType !== 'personal' || !str(conversation.id) || !TEAMS_ID.test(conversation.id)) return null;
  // Bots' ids start with 28:, people's with 29: (8: for some accounts).
  if (!str(from.id) || !TEAMS_ID.test(from.id) || from.id.startsWith('28:') || from.role === 'bot') return null;
  if (!str(activity.id) || !TEAMS_ID.test(activity.id)) return null;
  return {
    type: 'message',
    id: activity.id,
    conversation: { id: conversation.id, conversationType: 'personal' },
    from: { id: from.id },
    text: str(activity.text) ? activity.text : '',
    // Read again by the worker from what was kept, which holds the HTML itself.
    html: str(activity.html) ? activity.html : htmlOf(activity),
  };
}

function message(payload: unknown): ChatInbound | null {
  const kept = keep(obj(payload));
  if (!kept) return null;
  const text = kept.html !== null ? typedText(kept.html) : kept.text.trim();
  if (!text) return null; // A picture or a sticker only: nothing typed.
  return {
    person: kept.from.id,
    conversation: nodstepChat(kept.conversation.id),
    message: kept.id,
    // A one-to-one chat has no threads. A message written with Teams' "Reply" on another stands in for one.
    thread: kept.html !== null ? quotedMessage(kept.html) : null,
    text,
  };
}

function create(ctx: ChannelContext): Channel {
  /** The settings in use, or why they cannot be. */
  function config(): Config {
    const saved = ctx.settings();
    if (!saved) throw new TeamsError('Microsoft Teams is not connected.');
    const serviceUrl = serviceUrlOf(saved.serviceUrl);
    if (!serviceUrl) throw new TeamsError('The service URL in the Teams settings is not one of Microsoft\'s.');
    return { tenantId: (saved.tenantId ?? '').trim().toLowerCase(), appId: (saved.appId ?? '').trim().toLowerCase(), appPassword: saved.appPassword ?? '', serviceUrl };
  }

  async function chatWith(person: string): Promise<string> {
    return personalChat(ctx.company(), config(), person);
  }

  return {
    workspace() {
      const tenantId = ctx.settings()?.tenantId?.trim().toLowerCase();
      return tenantId ? { id: tenantId, name: 'Microsoft 365 tenant ' + tenantId } : null;
    },

    setup: () => ({
      about:
        'People can chat with the Nodstep bot in Microsoft Teams to start a job, as they do by email, and answer approvals with buttons. Each person first links their own Teams account from a link the bot gives them, signed in here. Nodstep reads only messages sent to it in a one-to-one chat, never teams, channels or group chats.',
      fields: [
        { key: 'tenantId', label: 'App Tenant ID', secret: false, required: true, placeholder: '00000000-0000-0000-0000-000000000000' },
        { key: 'appId', label: 'Microsoft App ID', secret: false, required: true, placeholder: '00000000-0000-0000-0000-000000000000' },
        { key: 'appPassword', label: 'Client secret (its Value)', secret: true, required: true },
        { key: 'serviceUrl', label: 'Service URL (leave empty unless Microsoft gives you another)', secret: false, required: false, placeholder: DEFAULT_SERVICE_URL },
      ],
      steps: [
        {
          text: 'In the Azure portal, create an Azure Bot. Under Microsoft App ID choose Single Tenant and "Create new Microsoft App ID". The free pricing tier is enough.',
        },
        { text: 'In the new bot, open Configuration and set the Messaging endpoint to this address. Apply.', copy: { label: 'Messaging endpoint', value: ctx.appUrl(HOOK) } },
        {
          text: 'On the same page, copy the Microsoft App ID and the App Tenant ID into the boxes below. Then choose Manage Password, add a new client secret, and copy its Value (not its Secret ID) into the third box.',
        },
        { text: 'In the bot, open Channels and add Microsoft Teams. Then save here: Nodstep checks the IDs and the secret with Microsoft.' },
        {
          text: 'So that people can find the bot in Teams: in the Teams Developer Portal (dev.teams.microsoft.com), choose Apps, New app. Under App features add a Bot, choose "Enter a bot ID", give the Microsoft App ID, and tick the Personal scope only. Then Publish, Publish to your org. A Teams admin approves it in the Teams admin center, under Manage apps.',
        },
      ],
      details: [{ label: 'Messaging endpoint', value: ctx.appUrl(HOOK) }],
      notes: [
        'A client secret expires on the date chosen when it was added in Azure. Before then, add a new one under Manage Password in the Azure Bot and save it here, or the bot stops answering.',
        'Teams has no threads in a one-to-one chat. To answer a question the bot asked, people use Reply on the bot\'s message.',
      ],
      needsPublicAddress: true,
    }),

    async test(input) {
      const tenantId = (input.tenantId ?? '').trim().toLowerCase();
      const appId = (input.appId ?? '').trim().toLowerCase();
      const appPassword = (input.appPassword ?? '').trim();
      if (!GUID.test(tenantId)) return { ok: false, error: 'Give the App Tenant ID from the Azure Bot\'s Configuration: 36 letters, digits and hyphens.' };
      if (!GUID.test(appId)) return { ok: false, error: 'Give the Microsoft App ID from the Azure Bot\'s Configuration: 36 letters, digits and hyphens.' };
      if (!appPassword) return { ok: false, error: 'Give the client secret\'s Value, from Manage Password in the Azure Bot.' };
      if (!serviceUrlOf(input.serviceUrl)) return { ok: false, error: 'The service URL must be an https address of Microsoft Teams, or left empty.' };
      try {
        await signIn({ tenantId, appId, appPassword });
      } catch (err) {
        return { ok: false, error: err instanceof TeamsError ? err.message : 'Microsoft could not be reached.' };
      }
      return { ok: true, workspace: { id: tenantId, name: 'Microsoft 365 tenant ' + tenantId }, detail: 'the bot ' + appId + ' in the Microsoft 365 tenant ' + tenantId };
    },

    hooks: {
      /** Everything Teams delivers: messages people send the bot, and clicks on its buttons. */
      async messages(request): Promise<HookResult> {
        const saved = ctx.settings();
        const appId = saved?.appId?.trim().toLowerCase();
        if (!saved || !appId) return { refused: 'not connected', message: 'Microsoft Teams is not connected.' };
        let activity: Record<string, unknown> = {};
        try {
          activity = obj(JSON.parse(request.body));
        } catch {
          // Checked below like any other: a delivery that is not JSON is not signed for its address either.
        }
        const check = await checkDelivery(request.headers, appId, activity.serviceUrl);
        if (!check.ok) return { refused: check.reason, message: 'Not from Microsoft Teams.' };

        const tenant = obj(activity.conversation).tenantId ?? obj(obj(activity.channelData).tenant).id;
        if (!str(tenant) || tenant.toLowerCase() !== saved.tenantId?.trim().toLowerCase()) {
          return { refused: 'another tenant', message: 'Not from this company\'s Microsoft 365 tenant.', detail: { tenantId: str(tenant) ? tenant.slice(0, 64) : null } };
        }
        // Only Teams, and only one-to-one chats. Teams is told "received" for the rest, or it would send them again.
        if (activity.channelId !== ID || activity.type !== 'message') return { reply: '' };
        const conversation = obj(activity.conversation);
        if (conversation.conversationType !== 'personal' || !str(conversation.id) || !TEAMS_ID.test(conversation.id)) return { reply: '' };

        const click = clickOf(activity.value);
        if (activity.value !== undefined) {
          const from = obj(activity.from).id;
          if (!click || !str(from) || !TEAMS_ID.test(from) || !str(activity.replyToId) || !TEAMS_ID.test(activity.replyToId)) return { reply: '' };
          return {
            reply: '',
            click: {
              person: from,
              action: click.action,
              itemId: click.itemId,
              conversation: nodstepChat(conversation.id),
              message: activity.replyToId,
              thread: null,
              context: { lines: click.lines },
            },
          };
        }

        const kept = keep(activity);
        if (!kept || !message(kept)) return { reply: '' };
        // Teams' own ids, together: a message id is unique only within its chat.
        const eventId = createHash('sha256').update(kept.conversation.id + '\n' + kept.id).digest('hex');
        return { reply: '', queue: [{ eventId, payload: kept }] };
      },
    },

    message,

    async send(to: ChatTarget, content: ChatContent) {
      // A bot can send a file in Teams only once the person accepts it. Refused before anything is posted, so it all goes by email.
      if (content.files?.length) throw new TeamsError('Microsoft Teams cannot take files from Nodstep, so this goes by email.');
      const conversation = 'person' in to ? await chatWith(to.person) : teamsChat(to.conversation);
      const activity: Activity = {
        type: 'message',
        textFormat: 'xml',
        text: render(content.lines),
        ...(content.asks?.buttons ? { attachments: [approvalCard(content.asks.itemId, content.lines)] } : {}),
      };
      const thread = 'person' in to ? undefined : to.thread;
      const id = await postMessage(ctx.company(), config(), conversation, activity, thread);
      return { conversation: nodstepChat(conversation), message: id };
    },

    async closeButtons(click: ChatClick, outcome: string) {
      // What the message said stays; its buttons are replaced by what happened.
      const lines = linesOf(obj(click.context).lines);
      await updateMessage(ctx.company(), config(), teamsChat(click.conversation), click.message, {
        type: 'message',
        textFormat: 'xml',
        text: render([...lines, ...(lines.length ? [''] : []), { bold: outcome }]),
        attachments: [],
      });
    },

    async person(id: string): Promise<ChatPerson> {
      try {
        const settings = config();
        const found = await member(ctx.company(), settings, await chatWith(id), id);
        const name = (found.name || [found.givenName, found.surname].filter(Boolean).join(' ') || id).slice(0, 200);
        // A guest's address is one their own organisation, or they themselves, set: never vouched for by this tenant.
        if (found.userRole === 'guest' || (found.tenantId && found.tenantId.toLowerCase() !== settings.tenantId)) return { name, email: null };
        const email = (found.email ?? '').trim().toLowerCase();
        return { name, email: EMAIL.test(email) ? email : null };
      } catch (err) {
        return { name: id, email: null, emailProblem: err instanceof TeamsError ? err.message : 'Microsoft Teams could not be reached.' };
      }
    },

    noEmailHelp:
      'Microsoft Teams gives no email address for this account. A Microsoft 365 admin can give the account one in the Microsoft 365 admin center. Guest accounts cannot be linked.',
  };
}

const msteams: ChannelModule = { id: ID, name: 'Microsoft Teams', version: VERSION, create };
export default msteams;
