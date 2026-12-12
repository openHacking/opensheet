import { test } from 'node:test';
import { deepStrictEqual, equal, rejects } from 'node:assert/strict';
import { EventEmitter } from 'node:events';
import { createWorkerHeapSampler, startWorkerHeapSampling } from './worker-heap-sampler.mjs';

const engineUrl = 'http://127.0.0.1/assets/engine.worker-sample.js';
function fakeSession() {
  const session = new EventEmitter();
  const worker = (targetId) => ({ targetId, parentId: 'page', url: engineUrl });
  let workers = [worker('initial')];
  let rotateOnSample;
  const commands = [];
  session.send = async (command, params) => {
    switch (command) {
      case 'Target.getTargetInfo':
        return { targetInfo: { targetId: 'page' } };
      case 'Runtime.getIsolateId':
        return { id: 'page-isolate' };
      case 'Runtime.getHeapUsage':
        return { usedSize: 200 };
      case 'Target.getTargets':
        return {
          targetInfos: [
            ...workers,
            { ...worker('unrelated-page'), parentId: 'other' },
            { ...worker('unrelated-worker'), url: 'https://example.test/file.worker.js' },
          ],
        };
      case 'Target.attachToTarget':
        equal(params.flatten, false);
        return { sessionId: params.targetId };
      case 'Target.detachFromTarget':
        commands.push([params.sessionId, 'detach']);
        return {};
      case 'Target.sendMessageToTarget': {
        const { method, id } = JSON.parse(params.message);
        commands.push([params.sessionId, method]);
        if (method === 'Runtime.getHeapUsage' && rotateOnSample) {
          workers = [worker(rotateOnSample)];
          rotateOnSample = undefined;
        }
        const result =
          method === 'Runtime.getIsolateId'
            ? { id: `isolate-${params.sessionId}` }
            : method === 'Runtime.getHeapUsage'
              ? { usedSize: 500, backingStorageSize: 1000 }
              : {};
        session.emit('Target.receivedMessageFromTarget', {
          sessionId: params.sessionId,
          message: JSON.stringify({ id, result }),
        });
        return {};
      }
      default:
        throw new Error(`Unexpected command ${command}`);
    }
  };
  return {
    session,
    commands,
    replaceDuringSample: (id) => {
      rotateOnSample = id;
    },
    setTargets: (...ids) => {
      workers = ids.map(worker);
    },
  };
}

test('the lifecycle sampler still selects the added Worker and collects garbage', async () => {
  const { session, commands, setTargets } = fakeSession();
  const sampler = await createWorkerHeapSampler(session, engineUrl);
  setTargets('initial', 'replacement');
  const sample = await sampler.sample();
  equal(sample.targetId, 'replacement');
  deepStrictEqual(commands, [
    ['replacement', 'Runtime.getIsolateId'],
    ['replacement', 'HeapProfiler.collectGarbage'],
    ['replacement', 'Runtime.getHeapUsage'],
    ['replacement', 'detach'],
  ]);
});

test('lifecycle phase samples can skip forced GC and require the original Worker', async () => {
  const { session, commands, setTargets } = fakeSession();
  const sampler = await createWorkerHeapSampler(session, engineUrl);
  setTargets('replacement');
  await rejects(sampler.sample({ collectGarbage: false }), /original playground engine Worker/);
  setTargets('initial', 'replacement');
  const sample = await sampler.sample({ collectGarbage: false });
  equal(sample.targetId, 'replacement');
  deepStrictEqual(commands, [
    ['replacement', 'Runtime.getIsolateId'],
    ['replacement', 'Runtime.getHeapUsage'],
    ['replacement', 'detach'],
  ]);
});

test('capacity samples distinguish Worker replacement from stable phase measurements', async () => {
  const { session, commands, setTargets, replaceDuringSample } = fakeSession();
  let phase = 'ready';
  let transition = false;
  const sampler = await startWorkerHeapSampling(
    session,
    engineUrl,
    async () => {
      const previous = phase;
      if (transition) {
        phase = 'verify';
        transition = false;
      }
      return { phase: previous };
    },
    60000,
  );
  try {
    await sampler.take();
    setTargets('next', 'initial');
    await sampler.take();
    setTargets();
    await sampler.take();
    setTargets('next');
    phase = 'reopen';
    transition = true;
    await sampler.take();
    await sampler.take();
    replaceDuringSample('later');
    await sampler.take();
    const { samples, forcedGarbageCollection } = sampler.snapshot();
    equal(forcedGarbageCollection, false);
    deepStrictEqual(
      samples.map(({ status }) => status),
      ['sampled', 'multiple-targets', 'no-target', 'transition', 'sampled', 'transition'],
    );
    deepStrictEqual(samples[4].phaseBefore, { phase: 'verify' });
    deepStrictEqual(samples[4].worker, {
      targetId: 'next',
      isolateId: 'isolate-next',
      heap: { usedSize: 500, backingStorageSize: 1000 },
    });
    deepStrictEqual(samples[4].pageHeap, { usedSize: 200 });
    deepStrictEqual(samples[5].targetsBefore, ['next']);
    deepStrictEqual(samples[5].targetsAfter, ['later']);
    equal(
      commands.some(([, method]) => method === 'HeapProfiler.collectGarbage'),
      false,
    );
  } finally {
    await sampler.stop();
  }
});
