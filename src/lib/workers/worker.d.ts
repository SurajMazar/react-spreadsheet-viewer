/**
 * Vite's `?worker&inline` import, declared locally.
 *
 * The library does not reference `vite/client` types — that would put Vite's
 * ambient DOM and env declarations into the published `.d.ts` — so the one
 * form this package uses is declared here instead.
 */
declare module '*?worker&inline' {
  const WorkerFactory: new () => Worker;
  export default WorkerFactory;
}
