/** Dispara la descarga de un blob con el nombre indicado */
export function saveBlob(blob: Blob, fileName: string) {
  const url = URL.createObjectURL(blob)
  const link = document.createElement('a')

  link.href = url
  link.download = fileName
  document.body.appendChild(link)
  link.click()
  link.remove()

  // El navegador necesita un instante antes de soltar la URL
  setTimeout(() => URL.revokeObjectURL(url), 1000)
}

/** Quita la extensión del nombre para poder añadirle sufijos */
export function stripExtension(fileName: string) {
  const dot = fileName.lastIndexOf('.')

  return dot > 0 ? fileName.slice(0, dot) : fileName
}

/** Reemplaza los caracteres que Windows no acepta en un nombre de archivo */
export function safeFileName(name: string) {
  return name.replace(/[\\/:*?"<>|]/g, '-').trim()
}
