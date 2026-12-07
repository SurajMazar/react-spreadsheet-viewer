/**
 * Running a parse in the worker, from the main thread.
 *
 * This module is only ever reached through a dynamic `import()`, which keeps
 * the inlined worker out of the library's main chunk: `sheet-viewer.js` is
 * unchanged and the worker arrives as its own lazy chunk on the first parse.
 *
 * `?worker&inline` builds the worker standalone and embeds it, so the library
 * ships one file and a consumer needs no copy step, no asset path and no
 * bundler configuration. The cost is that the worker starts from a `blob:`
 * URL, which a strict `worker-src` CSP will refuse — hence
 * {@link runParseInWorker} reporting that it could not start rather than
 * throwing, so the caller can parse on the main thread instead.
 */
import ParseWorker from './parseWorker?worker&inline';
import type { ParseRequest, ParseResponse } from './parseWorker';
import type { ParsedWorkbook } from '../utils/parseWorkbook';
import type { ResolvedSheetLimits } from '../utils/sheetBounds';

/** Distinguishes "the worker could not start" from "the workbook is bad". */
export class WorkerUnavailableError extends Error {
  constructor(message: string) {
    super(message);
    this.name = 'WorkerUnavailableError';
  }
}

/**
 * Parse `buffer` in a worker.
 *
 * Throws {@link WorkerUnavailableError} when the worker cannot be started or
 * dies before answering — the caller should then parse on the main thread.
 * Any other error is the workbook's and should be shown to the user.
 *
 * The worker is terminated either way; one is created per parse, because a
 * parse holds a workbook's worth of memory and pooling it would keep that
 * alive between files.
 */
export function runParseInWorker(
  buffer: ArrayBuffer,
  fileName: string,
  limits: ResolvedSheetLimits,
  onProgress: (progress: number, status?: string) => void,
): Promise<ParsedWorkbook> {
  let worker: Worker;
  try {
    worker = new ParseWorker();
  } catch (err) {
    throw new WorkerUnavailableError(
      err instanceof Error ? err.message : 'Worker could not be created',
    );
  }

  return new Promise<ParsedWorkbook>((resolve, reject) => {
    let settled = false;
    const finish = (fn: () => void) => {
      if (settled) return;
      settled = true;
      worker.terminate();
      fn();
    };

    worker.onmessage = (event: MessageEvent<ParseResponse>) => {
      const message = event.data;
      if (message.type === 'progress') {
        onProgress(message.progress, message.status);
        return;
      }
      if (message.type === 'done') {
        finish(() => resolve(message.result));
        return;
      }
      finish(() => reject(new Error(message.message)));
    };

    // Fires when the worker script itself fails to load or run — a blocked
    // `blob:`, a missing feature in an older engine. The workbook never got
    // as far as being read, so the main thread should try it.
    worker.onerror = (event) => {
      finish(() =>
        reject(new WorkerUnavailableError(event.message || 'Parse worker failed to start')),
      );
    };
    worker.onmessageerror = () => {
      finish(() => reject(new Error('The parsed workbook could not be sent back from the worker')));
    };

    // The buffer is copied rather than transferred: `source` may be an
    // ArrayBuffer the consumer still holds, and detaching it under them would
    // be a surprising side effect of rendering. A copy of even a 40 MB
    // workbook is a memcpy, and small against the parse.
    const request: ParseRequest = { buffer, fileName, limits };
    try {
      worker.postMessage(request);
    } catch (err) {
      finish(() =>
        reject(
          new WorkerUnavailableError(
            err instanceof Error ? err.message : 'Workbook could not be sent to the worker',
          ),
        ),
      );
    }
  });
}
