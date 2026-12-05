/**
 * The only node shape `parse` reads. A browser DOM `Element` satisfies it structurally, `readXml` produces it, and
 * officeview's ordered XML can be adapted to it without re-serialising.
 */
export interface OmmlNodeLike {
  /** 1 element, 3 text, 4 CDATA; anything else is skipped. */
  readonly nodeType: number
  readonly namespaceURI?: string | null
  readonly localName?: string | null
  /** The text of a text or CDATA node. */
  readonly nodeValue?: string | null
  readonly childNodes?: ArrayLike<OmmlNodeLike>
  getAttributeNS?(namespace: string | null, localName: string): string | null
}
