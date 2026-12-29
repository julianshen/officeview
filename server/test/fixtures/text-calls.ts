/** Records every text call a native server canvas gets, with the language and font the canvas really has at that moment. */
import { createCanvas } from '@napi-rs/canvas'

export interface TextCall { method: 'fillText' | 'strokeText' | 'measureText'; text: string; lang: string; font: string; width?: number }

export function recordTextCalls(): { calls: TextCall[]; stop(): void } {
  const calls: TextCall[] = []
  const proto = Object.getPrototypeOf(createCanvas(1, 1).getContext('2d')) as Record<string, (...a: unknown[]) => unknown>
  const originals = (['fillText', 'strokeText', 'measureText'] as const).map((method) => [method, proto[method]!] as const)
  for (const [method, original] of originals) {
    proto[method] = function (this: { lang: string; font: string }, ...args: unknown[]) {
      const result = original.apply(this, args)
      calls.push({ method, text: String(args[0]), lang: this.lang, font: this.font, ...(method === 'measureText' ? { width: (result as { width: number }).width } : {}) })
      return result
    }
  }
  return { calls, stop() { for (const [method, original] of originals) proto[method] = original } }
}
