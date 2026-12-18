const kinds: Readonly<Record<string, string>> = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', webp: 'image/webp', bmp: 'image/bmp', svg: 'image/svg+xml' }
export interface OpenPicture { readonly picture: ImageBitmap; readonly width: number; readonly height: number }
export async function openPicture(name: string, bytes: Uint8Array): Promise<OpenPicture> {
  const type = kinds[name.slice(name.lastIndexOf('.') + 1).toLowerCase()] ?? 'image/png', picture = await createImageBitmap(new Blob([new Uint8Array(bytes)], { type }))
  return { picture, width: picture.width, height: picture.height }
}
