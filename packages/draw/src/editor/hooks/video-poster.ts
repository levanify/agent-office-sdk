import { Lifetime } from './lifetime.ts'

export async function videoPoster(file: File): Promise<Uint8Array> {
  const life = new Lifetime()
  const video = document.createElement('video')
  const url = URL.createObjectURL(file)
  try {
    video.muted = true
    video.playsInline = true
    await new Promise<void>((resolve, reject) => {
      const failed = () => {
        reject(new Error('This movie needs a poster image'))
      }
      life.listen<HTMLVideoElementEventMap, 'error'>(video, 'error', failed)
      life.listen<HTMLVideoElementEventMap, 'loadeddata'>(video, 'loadeddata', () => {
        video.currentTime = 0
      })
      life.listen<HTMLVideoElementEventMap, 'seeked'>(video, 'seeked', () => {
        resolve()
      })
      life.after(12000, failed)
      video.src = url
    })
    const scale = Math.min(1, 1280 / video.videoWidth, 720 / video.videoHeight)
    const frame = new OffscreenCanvas(
      Math.max(1, Math.round(scale * video.videoWidth)),
      Math.max(1, Math.round(scale * video.videoHeight)),
    )
    const context = frame.getContext('2d')
    if (context === null) throw new Error('Cannot capture the first frame')
    context.drawImage(video, 0, 0, frame.width, frame.height)
    const image = await frame.convertToBlob({ type: 'image/png' })
    return new Uint8Array(await image.arrayBuffer())
  } finally {
    life.close()
    video.removeAttribute('src')
    video.load()
    URL.revokeObjectURL(url)
  }
}
