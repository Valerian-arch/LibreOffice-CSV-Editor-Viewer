// Lets TypeScript import the binary template files bundled by esbuild (see esbuild.config.mjs).
declare module "*.ods" {
  const data: Uint8Array;
  export default data;
}

declare module "*.odt" {
  const data: Uint8Array;
  export default data;
}
