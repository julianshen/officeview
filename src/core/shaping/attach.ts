/**
 * Carries a document's shaper with its font resolver. Drawing text is measured in several places (layout, autofit,
 * slide preparation) and painted in another, each given the same resolver: a shaper that travels with it is used by
 * all of them or by none, so text is always drawn by whatever measured it. Import-safe: no engine here.
 */
import type { TextShaper } from './types'

type Resolver = (family: string) => string

const attached = new WeakMap<Resolver, TextShaper>()

/** `resolve` with `shaper` attached, as a new function: the one passed in stays without a shaper. */
export function withAttachedShaper<F extends Resolver>(resolve: F, shaper: TextShaper | undefined): F {
  if (!shaper) return resolve
  const carrier = ((family: string) => resolve(family)) as F
  attached.set(carrier, shaper)
  return carrier
}

/** The shaper `resolve` carries, if any. */
export function attachedShaper(resolve: Resolver | undefined): TextShaper | undefined {
  return resolve ? attached.get(resolve) : undefined
}
