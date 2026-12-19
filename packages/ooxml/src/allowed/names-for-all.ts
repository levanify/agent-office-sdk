const fileLike = /^[^\\/]*[\\/].*\.\w{2,5}$|\b[A-Za-z]:\\|^\\\\|^file:|\.(?:png|jpe?g|gif|bmp|tiff?|webp|svg|[ew]mf|heic|pdf|psd)(?:$|[?#])/i, address = /\b[a-z][a-z\d+.-]*:\/\/|\bwww\.|\bmailto:|\bdata:\w+\//i
export const textForAll = (said: string): string | undefined => (fileLike.test(said) || address.test(said) ? undefined : said)
export const nameForAll = (name: string): string => textForAll(name) ?? 'Picture'
