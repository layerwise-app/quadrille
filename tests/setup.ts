// The formula engine expects to run in a browser worker.
const scope = globalThis as Record<string, unknown>;
scope.self ??= globalThis;
scope.addEventListener ??= () => {};
scope.postMessage ??= () => {};
