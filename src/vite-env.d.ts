/// <reference types="vite/client" />

declare module "docxtemplater" {
  export default class Docxtemplater {
    constructor(zip: unknown, options?: Record<string, unknown>);
    render(data: Record<string, unknown>): void;
    getZip(): {
      generate(options: {
        type: "uint8array" | "blob" | "arraybuffer";
        compression?: string;
      }): Uint8Array;
    };
  }
}

declare module "pizzip" {
  export default class PizZip {
    constructor(data?: ArrayBuffer | Uint8Array | string);
  }
}
