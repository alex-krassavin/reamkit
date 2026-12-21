/**
 * No test downloads the Noto Emoji face. A document that holds an emoji no
 * other face draws asks the network for it (see `isEmojiGap`); a test sets its
 * own fonts or a `fontFetch` stub instead. Any request for the face through the
 * global `fetch` is answered 403 without reaching the network, and fails the
 * test that made it.
 */
import { afterEach } from 'vitest';

const asked: Array<string> = [];
const networkFetch = globalThis.fetch.bind(globalThis);

const guarded: typeof fetch = (input, init) => {
  const url = typeof input === 'string' ? input : input instanceof URL ? input.href : input.url;
  if (!url.includes('/noto-emoji')) return networkFetch(input, init);
  asked.push(url);
  return Promise.resolve(new Response(null, { status: 403 }));
};
(globalThis as { fetch: typeof fetch }).fetch = guarded;

afterEach(() => {
  if (asked.length === 0) return;
  const urls = asked.splice(0);
  throw new Error(
    `the test asked the network for Noto Emoji (${urls.join(', ')}): pass \`fonts\` or a \`fontFetch\` stub`,
  );
});
