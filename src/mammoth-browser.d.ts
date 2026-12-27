declare module "mammoth/mammoth.browser" {
  type ConvertOptions = { arrayBuffer: ArrayBuffer };
  type ConversionResult = { value: string; messages: Array<{ type: string; message: string }> };
  export function convertToHtml(input: ConvertOptions, options?: { includeDefaultStyleMap?: boolean }): Promise<ConversionResult>;
}
