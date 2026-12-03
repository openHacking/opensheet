import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import test from 'node:test';
import { playgroundNoticePlugins } from './notices.mjs';

const app = createRequire(new URL('../package.json', import.meta.url));
const core = createRequire(new URL('../packages/core/package.json', import.meta.url));
const chunk = (...paths) => ({
  'entry.js': {
    type: 'chunk',
    modules: Object.fromEntries(paths.map((path) => [path, { renderedLength: 10 }])),
  },
});
const page = chunk(core.resolve('immer'), app.resolve('lucide'), core.resolve('zod'));
const worker = chunk(app.resolve('xlsx'), core.resolve('zod'));

function check(workerBundle) {
  const notices = playgroundNoticePlugins();
  notices.worker.plugins()[0].generateBundle({}, workerBundle);
  notices.plugins[0].generateBundle.call(
    {
      error: (message) => {
        throw new Error(message);
      },
    },
    {},
    page,
  );
}

test('matches the published notices to dependencies in page and Worker chunks', () => {
  assert.doesNotThrow(() => check(worker));
  assert.throws(() => check(chunk(core.resolve('zod'))), /notices differ.*lucide/);
});

test('rejects a new dependency contributed only by a Worker', () => {
  assert.throws(
    () => check(chunk(app.resolve('xlsx'), app.resolve('react'))),
    /notices differ.*react@19\.2\.0/,
  );
});
