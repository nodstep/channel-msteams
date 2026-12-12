/**
 * The Approve and Reject buttons under an approval, as an Adaptive Card, and
 * reading a click on one of them.
 *
 * A click comes back as a message whose value is the button's data: which
 * button, the approval's id, and the message's lines, so the message can be
 * shown again, without its buttons, once the click is decided. Teams lets a
 * bot replace a message, but not read one.
 */
import type { ChatLine } from '@nodstep/channel-sdk';

/** Marks a click as one of Nodstep's buttons. */
const MARK = 'nodstep';

export function approvalCard(itemId: string, lines: ChatLine[]) {
  const button = (action: 'approve' | 'reject', title: string, style: string) => ({ type: 'Action.Submit', title, style, data: { [MARK]: action, itemId, lines } });
  return {
    contentType: 'application/vnd.microsoft.card.adaptive',
    content: {
      type: 'AdaptiveCard',
      $schema: 'http://adaptivecards.io/schemas/adaptive-card.json',
      version: '1.4',
      body: [{ type: 'TextBlock', text: 'Your decision', weight: 'Bolder', wrap: true }],
      actions: [button('approve', 'Approve', 'positive'), button('reject', 'Reject', 'destructive')],
    },
  };
}

/** At most this many lines, of at most this many characters, are taken back from a click. */
const MOST_LINES = 60;
const LONGEST = 4000;

const text = (value: unknown): value is string => typeof value === 'string' && value.length <= LONGEST;

/**
 * The lines a click carries back, only as far as they are lines. They come
 * from the person's Teams app, so they are shown only as escaped text, in
 * their own chat with the bot.
 */
export function linesOf(value: unknown): ChatLine[] {
  if (!Array.isArray(value)) return [];
  return value.slice(0, MOST_LINES).flatMap((line): ChatLine[] => {
    if (text(line)) return [line];
    if (typeof line !== 'object' || line === null) return [];
    const l = line as Record<string, unknown>;
    if (text(l.bold)) return [{ bold: l.bold }];
    if (text(l.text) && text(l.link)) return [{ text: l.text, link: l.link }];
    return [];
  });
}

/** A click on one of Nodstep's buttons, from a message's value, or null. */
export function clickOf(value: unknown): { action: 'approve' | 'reject'; itemId: string; lines: ChatLine[] } | null {
  if (typeof value !== 'object' || value === null) return null;
  const v = value as Record<string, unknown>;
  const action = v[MARK];
  if ((action !== 'approve' && action !== 'reject') || typeof v.itemId !== 'string' || !/^[A-Za-z0-9_-]{1,100}$/.test(v.itemId)) return null;
  return { action, itemId: v.itemId, lines: linesOf(v.lines) };
}
