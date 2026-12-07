/**
 * The parse worker.
 *
 * `XLSX.read` is one synchronous call — on a 24 MB workbook it holds the
 * thread for several seconds — so the `requestAnimationFrame` yields the
 * pipeline takes between its steps cannot break it up. On the main thread the
 * tab is hard-frozen for the whole parse: no scrolling, no clicks, not even a
 * spinner that animates. Moving the pipeline here leaves the main thread with
 * only the cost of receiving the result.
 *
 * Bundled standalone and inlined into the library (`?worker&inline` in
 * `parseClient.ts`), so a consumer needs no extra file, no copy step and no
 * build configuration.
 */
import { parseWorkbookBuffer } from '../utils/parseWorkbook';
import type { ParsedWorkbook } from '../utils/parseWorkbook';
import type { ResolvedSheetLimits } from '../utils/sheetBounds';

/** What the main thread sends. */
export interface ParseRequest {
  buffer: ArrayBuffer;
  fileName: string;
  limits: ResolvedSheetLimits;
}

/** What comes back. One `done` or one `error` ends the exchange. */
export type ParseResponse =
  | { type: 'progress'; progress: number; status?: string }
  | { type: 'done'; result: ParsedWorkbook }
  | { type: 'error'; message: string };

const ctx = self as unknown as Worker;

/** Nothing else runs on this thread, so there is nothing to yield to. */
const noYield = (): Promise<void> => Promise.resolve();

ctx.onmessage = async (event: MessageEvent<ParseRequest>) => {
  const { buffer, fileName, limits } = event.data;

  try {
    const result = await parseWorkbookBuffer(buffer, fileName, limits, {
      onProgress: (progress, status) => {
        ctx.postMessage({ type: 'progress', progress, status } satisfies ParseResponse);
      },
      yieldToHost: noYield,
    });

    try {
      ctx.postMessage({ type: 'done', result } satisfies ParseResponse);
    } catch (err) {
      // Something in the result would not survive the structured clone —
      // `!images` is the only part SheetJS fills with shapes we do not
      // control, so drop it and send the sheets rather than failing the parse.
      if (!(err instanceof Error) || err.name !== 'DataCloneError') throw err;
      ctx.postMessage({
        type: 'done',
        result: { ...result, images: {} },
      } satisfies ParseResponse);
    }
  } catch (err) {
    ctx.postMessage({
      type: 'error',
      message: err instanceof Error ? err.message : String(err),
    } satisfies ParseResponse);
  }
};
