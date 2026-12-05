/**
 * The bundled STIX Two Math font (v2.13 b171, SIL OFL 1.1; see fonts/PROVENANCE.json). A separate entry point
 * (`@officeview/omml/stix-two-math`) so callers that bring their own math font never reference the file.
 */

// WHATWG URL exists in every host the package targets; declared locally because the package has no DOM or Node types.
declare const URL: new (url: string, base: string) => FontUrl

/** A WHATWG `URL` at runtime; typed structurally so the package needs no host type definitions. */
export type FontUrl = { readonly href: string; toString(): string }

export function stixTwoMathUrl(): FontUrl {
  return new URL('../fonts/STIXTwoMath-Regular.otf', import.meta.url)
}
