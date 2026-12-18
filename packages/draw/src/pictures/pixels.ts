export interface Pixels { readonly width: number; readonly height: number; readonly data: Uint8ClampedArray<ArrayBuffer> }
export const mostPixels = 64_000_000
export const blankPixels = (width: number, height: number): Pixels => ({ width, height, data: new Uint8ClampedArray(width * height * 4) })
export const fits = (width: number, height: number): boolean => width > 0 && height > 0 && width * height <= mostPixels
