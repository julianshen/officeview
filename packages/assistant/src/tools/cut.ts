const isHighSurrogate = (unit: number) => unit >= 0xd800 && unit <= 0xdbff

/** `text` whole when it fits in `max` characters, else its start and `…` in `max` characters, never splitting a surrogate pair. */
export function cutText(text: string, max: number): string {
  if (text.length <= max) return text
  let end = Math.max(0, max - 1)
  if (end > 0 && isHighSurrogate(text.charCodeAt(end - 1))) end -= 1
  return `${text.slice(0, end)}…`
}
