/// <reference types="vite/client" />

declare const pixso: any;
declare const __html__: string;

declare module "canvas2svg" {
  class C2S {
    constructor(width: number, height: number, options?: any);
    getSerializedSvg(includeXmlDeclaration?: boolean): string;
    getSvg(): SVGElement;
  }
  export default C2S;
}
