/** An `rgb()` or `#rrggbb` colour as the six hex digits OOXML stores; null for a name or none */
export function cssHex(css: string): string | null {
  const rgb = /rgba?\((\d+)[,\s]+(\d+)[,\s]+(\d+)/.exec(css)
  if (rgb) {
    return [rgb[1], rgb[2], rgb[3]]
      .map((n) => Number(n).toString(16).padStart(2, '0'))
      .join('')
      .toUpperCase()
  }
  const hex = /^#([0-9a-fA-F]{6})$/.exec(css.trim())
  return hex ? hex[1]!.toUpperCase() : null
}
