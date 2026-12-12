declare module "mammoth/mammoth.browser.min.js" {
  // eslint-disable-next-line @typescript-eslint/no-explicit-any
  const m: any;
  export default m;
}
declare module "*?worker&inline" {
  const W: { new (): Worker };
  export default W;
}
