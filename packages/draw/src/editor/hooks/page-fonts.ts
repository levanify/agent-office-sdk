export class PageFonts {
  readonly #known = new Map<string, FontFace>()
  readonly familyOf = (key: string, bytes: Uint8Array, { ascent, descent }: { readonly ascent: number; readonly descent: number }): string => {
    const family = `ao ${key}`
    if (!this.#known.has(family)) {
      const face = new FontFace(family, new Uint8Array(bytes), { ascentOverride: `${ascent * 100}%`, descentOverride: `${descent * 100}%`, lineGapOverride: '0%' })
      this.#known.set(family, face)
      document.fonts.add(face)
    }
    return family
  }
  readonly close = (): void => {
    for (const face of this.#known.values()) document.fonts.delete(face)
    this.#known.clear()
  }
}
