// Playwright exposes a page CDP session. Nested target messages address the Worker from it.
export async function createWorkerHeapSampler(cdp, engineUrl) {
  const { targetInfo: page } = await cdp.send('Target.getTargetInfo');
  const { id: pageIsolateId } = await cdp.send('Runtime.getIsolateId');
  const targets = async () => {
    const { targetInfos } = await cdp.send('Target.getTargets', {
      filter: [{ type: 'worker' }, { exclude: true }],
    });
    return targetInfos
      .filter((target) => target.parentId === page.targetId && target.url === engineUrl)
      .map(({ targetId }) => targetId)
      .sort();
  };
  const baselineTargets = await targets();
  if (baselineTargets.length !== 1) throw new Error('Expected the playground engine Worker');

  let requestId = 0;
  async function sampleTarget(targetId, { collectGarbage = false } = {}) {
    const { sessionId } = await cdp.send('Target.attachToTarget', { targetId, flatten: false });
    async function workerCommand(method) {
      const id = ++requestId;
      let listener, timer;
      const reply = new Promise((resolve, reject) => {
        listener = (event) => {
          if (event.sessionId !== sessionId) return;
          const response = JSON.parse(event.message);
          if (response.id !== id) return;
          if (response.error) reject(new Error(response.error.message));
          else resolve(response.result);
        };
        cdp.on('Target.receivedMessageFromTarget', listener);
        timer = setTimeout(() => reject(new Error(`Timed out waiting for Worker ${method}`)), 5000);
      });
      try {
        const [result] = await Promise.all([
          reply,
          cdp.send('Target.sendMessageToTarget', {
            sessionId,
            message: JSON.stringify({ id, method }),
          }),
        ]);
        return result;
      } finally {
        clearTimeout(timer);
        cdp.off('Target.receivedMessageFromTarget', listener);
      }
    }

    try {
      const { id: isolateId } = await workerCommand('Runtime.getIsolateId');
      if (isolateId === pageIsolateId) throw new Error('Heap sample came from the main page');
      if (collectGarbage) await workerCommand('HeapProfiler.collectGarbage');
      return { targetId, isolateId, heap: await workerCommand('Runtime.getHeapUsage') };
    } finally {
      await cdp.send('Target.detachFromTarget', { sessionId });
    }
  }

  async function sample({ collectGarbage = true } = {}) {
    const current = await targets();
    const added = current.filter((id) => !baselineTargets.includes(id));
    if (baselineTargets.some((id) => !current.includes(id)))
      throw new Error('The original playground engine Worker is missing');
    if (added.length !== 1)
      throw new Error(`Expected one lifecycle engine Worker, got ${added.length}`);
    return sampleTarget(added[0], { collectGarbage });
  }

  return { pageIsolateId, baselineTargets, targets, sample, sampleTarget };
}

export async function startWorkerHeapSampling(cdp, engineUrl, readPhase, intervalMs = 1000) {
  const { pageIsolateId, targets, sampleTarget } = await createWorkerHeapSampler(cdp, engineUrl);
  const samples = [];
  const start = performance.now();
  let pending;
  async function take() {
    if (pending) return pending;
    const elapsedMs = Math.round(performance.now() - start);
    pending = (async () => {
      const sample = { elapsedMs };
      try {
        sample.phaseBefore = await readPhase();
        sample.targetsBefore = await targets();
        sample.pageHeap = await cdp.send('Runtime.getHeapUsage');
        if (sample.targetsBefore.length === 1) {
          try {
            sample.worker = await sampleTarget(sample.targetsBefore[0]);
          } catch (error) {
            sample.error = String(error.message);
          }
        }
        sample.targetsAfter = await targets();
        sample.phaseAfter = await readPhase();
        if (
          JSON.stringify(sample.phaseBefore) !== JSON.stringify(sample.phaseAfter) ||
          JSON.stringify(sample.targetsBefore) !== JSON.stringify(sample.targetsAfter)
        )
          sample.status = 'transition';
        else if (sample.error) sample.status = 'error';
        else if (sample.worker) sample.status = 'sampled';
        else sample.status = sample.targetsBefore.length ? 'multiple-targets' : 'no-target';
      } catch (error) {
        sample.status = 'error';
        sample.error = String(error.message);
      }
      sample.durationMs = Math.round(performance.now() - start) - elapsedMs;
      samples.push(sample);
    })();
    try {
      await pending;
    } finally {
      pending = undefined;
    }
  }
  const timer = setInterval(() => void take(), intervalMs);
  return {
    take,
    snapshot: () => ({
      intervalMs,
      engineUrl,
      pageIsolateId,
      forcedGarbageCollection: false,
      samples: [...samples],
    }),
    stop: async () => {
      clearInterval(timer);
      await pending;
    },
  };
}
