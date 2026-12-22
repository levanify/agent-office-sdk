const scanBytes = () =>
  Buffer.from(
    '/9j/4AAQSkZJRgABAQAAAQABAAD/4gHYSUNDX1BST0ZJTEUAAQEAAAHIAAAAAAQwAABtbnRyUkdCIFhZWiAH4AABAAEAAAAAAABhY3NwAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAQAA9tYAAQAAAADTLQAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAlkZXNjAAAA8AAAACRyWFlaAAABFAAAABRnWFlaAAABKAAAABRiWFlaAAABPAAAABR3dHB0AAABUAAAABRyVFJDAAABZAAAAChnVFJDAAABZAAAAChiVFJDAAABZAAAAChjcHJ0AAABjAAAADxtbHVjAAAAAAAAAAEAAAAMZW5VUwAAAAgAAAAcAHMAUgBHAEJYWVogAAAAAAAAb6IAADj1AAADkFhZWiAAAAAAAABimQAAt4UAABjaWFlaIAAAAAAAACSgAAAPhAAAts9YWVogAAAAAAAA9tYAAQAAAADTLXBhcmEAAAAAAAQAAAACZmYAAPKnAAANWQAAE9AAAApbAAAAAAAAAABtbHVjAAAAAAAAAAEAAAAMZW5VUwAAACAAAAAcAEcAbwBvAGcAbABlACAASQBuAGMALgAgADIAMAAxADb/2wBDAAIBAQEBAQIBAQECAgICAgQDAgICAgUEBAMEBgUGBgYFBgYGBwkIBgcJBwYGCAsICQoKCgoKBggLDAsKDAkKCgr/2wBDAQICAgICAgUDAwUKBwYHCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgoKCgr/wAARCAAQAAwDASIAAhEBAxEB/8QAFgABAQEAAAAAAAAAAAAAAAAACAcJ/8QAKhAAAAUDAwMCBwAAAAAAAAAAAQIDBAUGBxMIERIUFRcAGAkjJCUyNEP/xAAUAQEAAAAAAAAAAAAAAAAAAAAA/8QAFBEBAAAAAAAAAAAAAAAAAAAAAP/aAAwDAQACEQMRAD8A1W1He7PzNM+MvdN2P6fovHHijsv66XPp+/8A3H8+fPP/AEyY/lY/V9slE1bC2ogmdd1NVMvMHYgvIOq3TiSyyaioir07oIdJNjkR5gju3KKYgkAgdURFQ4v1q2utLUepmpZmprI2smHy3R55Go/h01XXb1bZkgUuScYOCN32xQApcZQwlKVE25kjD6WmlyqrnV1ahGsrp1kxm3Ui+WPHrtLUS9FqItiCCWNaMmHTh2RTImqYFDimU6Z0xKTjsooH/9k=',
    'base64',
  )

const stream = (body: string, attrs = ''): string => `<< /Length ${body.length} ${attrs} >>\nstream\n${body}\nendstream`
export function mixedPdf(second = 'q 200 0 0 100 0 0 cm /Scan Do Q', trailer = '') {
  const objects = [
    '<< /Type /Catalog /Pages 2 0 R >>',
    '<< /Type /Pages /Count 2 /Kids [4 0 R 3 0 R] /MediaBox [0 0 200 100] >>',
    '<< /Type /Page /Parent 2 0 R /Contents 6 0 R /Resources << /XObject << /Scan 7 0 R >> >> >>',
    '<< /Type /Page /Parent 2 0 R /CropBox [10 20 190 90] /Rotate 90 /Resources << >> /Contents 5 0 R >>',
    stream('0 0 1 rg 10 20 30 40 re f'),
    stream(second),
    stream(
      scanBytes().toString('latin1'),
      '/Type /XObject /Subtype /Image /Filter /DCTDecode /Width 12 /Height 16 /ColorSpace /DeviceRGB /BitsPerComponent 8',
    ),
  ]
  let pdf = '%PDF-1.4\n%Private unreferenced material\n',
    rows = '0000000000 65535 f \n'
  for (const [i, body] of objects.entries()) {
    rows += `${String(pdf.length).padStart(10, '0')} 00000 n \n`
    pdf += `${i + 1} 0 obj\n${body}\nendobj\n`
  }
  const xref = pdf.length
  pdf += `xref\n0 ${objects.length + 1}\n${rows}trailer\n<< /Size ${objects.length + 1} /Root 1 0 R ${trailer} >>\nstartxref\n${xref}\n%%EOF\n`
  return Uint8Array.from(pdf, (c) => c.charCodeAt(0))
}
