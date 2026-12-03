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
  async function sample() {
    const added = (await targets()).filter((id) => !baselineTargets.includes(id));
    if (added.length !== 1)
      throw new Error(`Expected one lifecycle engine Worker, got ${added.length}`);
    const [targetId] = added;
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
      await workerCommand('HeapProfiler.collectGarbage');
      return { targetId, isolateId, heap: await workerCommand('Runtime.getHeapUsage') };
    } finally {
      await cdp.send('Target.detachFromTarget', { sessionId });
    }
  }

  return { pageIsolateId, baselineTargets, targets, sample };
}
