// Workerd supplies this module. Keep its environment typing separate from
// the browser globals used by the document editor in the same project.
declare module "cloudflare:workers" {
  export const env: import("./index").Env;
}
