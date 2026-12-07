// No credentials, request payloads or spreadsheet contents in performance artifacts.
export function summarizeDurations(samples) {
  const sorted = samples.filter(value => Number.isFinite(value) && value >= 0).slice().sort((a,b) => a-b);
  const percentile = q => sorted.length ? sorted[Math.max(0, Math.ceil(q * sorted.length)-1)] : null;
  return { count: sorted.length, totalMs: sorted.reduce((sum,value) => sum+value,0),
    p50Ms: percentile(0.5), p95Ms: percentile(0.95), maxMs: sorted.length ? sorted[sorted.length-1] : null };
}

export function buildPerformanceReport(selected, results, calls) {
  const executed = new Map(results.map(row => [row.id,row]));
  const operations = [...new Set(calls.map(row => row.operation))].sort().map(operation => {
    const group = calls.filter(row => row.operation === operation);
    const successful = group.filter(row => row.ok);
    return { operation, errors: group.length-successful.length,
      api: summarizeDurations(successful.map(row => row.elapsedMs)),
      server: summarizeDurations(successful.map(row => row.serverMs)),
      attempts: group.reduce((sum,row) => sum+(row.attempts || 1),0) };
  });
  const tags = [...new Set(selected.flatMap(row => row.tags || []))].sort().map(tag => {
    const group = selected.filter(row => (row.tags || []).includes(tag));
    return { tag, selected: group.length, passed: group.filter(row => executed.get(row.id)?.ok).length,
      failed: group.filter(row => executed.get(row.id)?.ok === false).length };
  });
  return { schemaVersion: 1, generatedAt: new Date().toISOString(),
    revision: process.env.GITHUB_SHA || null, selected: selected.length,
    executed: results.length, passed: results.filter(row => row.ok).length,
    failed: results.filter(row => !row.ok).length,
    notRun: selected.filter(row => !executed.has(row.id)).map(row => row.id),
    scenarios: results.map(row => ({id: row.id, ok: row.ok, elapsedMs: row.elapsedMs,
      apiCalls: calls.filter(call => call.scenario === row.id).length})),
    operations, tags,
    reset: summarizeDurations(calls.filter(row => row.operation === 'testResetEntornoQTAS' && row.ok).map(row => row.elapsedMs))
  };
}
