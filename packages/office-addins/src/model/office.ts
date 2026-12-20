export interface OfficeRuntime {
  readonly onReady: () => Promise<{ readonly host: string | null; readonly platform: string | null }>
  readonly context: {
    readonly requirements: { readonly isSetSupported: (name: string, version: string) => boolean }
    readonly document: { readonly mode: string }
  }
}
