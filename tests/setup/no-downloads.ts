/**
 * No test downloads anything. A page laid out without fonts asks the network for its
 * faces, and so does a document that holds an emoji no other face draws (see
 * `isEmojiGap`): such a test passes or fails with the connection. Any request through the
 * global `fetch` is answered 403 without reaching the network, and fails the test that
 * made it; one sets its own `fonts`, or a `fontFetch` stub.
 */
import { afterEach } from 'vitest';

const asked: Array<string> = [];

const guarded: typeof fetch = (input) => {
  asked.push(typeof input === 'string' ? input : input instanceof URL ? input.href : input.url);
  return Promise.resolve(new Response(null, { status: 403 }));
};
(globalThis as { fetch: typeof fetch }).fetch = guarded;

afterEach(() => {
  if (asked.length === 0) return;
  const urls = asked.splice(0);
  throw new Error(
    `the test asked the network for ${urls.join(', ')}: pass \`fonts\` or a \`fontFetch\` stub`,
  );
});
