import v8 from 'v8';
import { runInNewContext } from 'vm';

/**
 * Collects garbage, for tests of weak caches (WeakMap, WeakRef). Waits a
 * macrotask first: objects a WeakRef was dereferenced to stay alive until
 * the current job ends. Hold the cached object only through a WeakRef in
 * the test, or it can never be collected.
 */
export const collectGarbage = async (): Promise<void> => {
  v8.setFlagsFromString('--expose-gc');
  const gc = runInNewContext('gc') as () => void;
  for (let i = 0; i < 3; i++) {
    await new Promise((resolve) => setTimeout(resolve, 0));
    gc();
  }
};
