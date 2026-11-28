import { expect, test } from 'bun:test'
import JSZip from 'jszip'
import { OfficePackage } from '../../src/core/zip'
import { projectPackage } from '../src/policy'
import { readTree, type Node } from '../src/policy/tree'
import { hiddenFixtures } from '../../scripts/stream-s0/hidden-fixtures'
import { rejectionMessage } from './fixtures/rejection'

// What `readTree` does today with each input, captured by running it at 16063d9f. A faster
// `readTree` must refuse exactly these inputs, with exactly these messages, and build exactly
// these trees: the strip may never accept XML that it refuses today.
type Expected = { error: string } | { tree: Node }
const nest = (depth: number): string => '<a>'.repeat(depth) + '</a>'.repeat(depth)
const nestTree = (depth: number): Node => {
  let n: Node = { name: 'a', attrs: {}, children: [] }
  for (let i = 1; i < depth; i++) n = { name: 'a', attrs: {}, children: [n] }
  return { name: '#document', attrs: {}, children: [n] }
}
const battery: Array<[string, string, Expected]> = [
  ["unclosed", "<a><b></a>", {"error":"XML validation failed: {\"err\":{\"code\":\"InvalidTag\",\"msg\":\"Expected closing tag 'b' (opened in line 1, col 4) instead of closing tag 'a'.\",\"line\":1,\"col\":7}}"}],
  ["unclosed root", "<a>", {"error":"XML validation failed: {\"err\":{\"code\":\"InvalidTag\",\"msg\":\"Unclosed tag 'a'.\",\"line\":1,\"col\":1}}"}],
  ["mismatched", "<a><b></c></a>", {"error":"XML validation failed: {\"err\":{\"code\":\"InvalidTag\",\"msg\":\"Expected closing tag 'b' (opened in line 1, col 4) instead of closing tag 'c'.\",\"line\":1,\"col\":7}}"}],
  ["stray close", "<a/></a>", {"error":"XML validation failed: {\"err\":{\"code\":\"InvalidTag\",\"msg\":\"Closing tag 'a' has not been opened.\",\"line\":1,\"col\":5}}"}],
  ["duplicate attribute", "<a x=\"1\" x=\"2\"/>", {"error":"XML validation failed: {\"err\":{\"code\":\"InvalidAttr\",\"msg\":\"Attribute 'x' is repeated.\",\"line\":1,\"col\":10}}"}],
  ["unbound prefix", "<p:a/>", {"tree":{"name":"#document","attrs":{},"children":[{"name":"p:a","attrs":{},"children":[]}]}}],
  ["unbound attr prefix", "<a p:x=\"1\"/>", {"tree":{"name":"#document","attrs":{},"children":[{"name":"a","attrs":{"p:x":"1"},"children":[]}]}}],
  ["DOCTYPE", "<!DOCTYPE a><a/>", {"error":"unsupported-format: XML declarations"}],
  ["ENTITY", "<a><!ENTITY x \"y\"></a>", {"error":"unsupported-format: XML declarations"}],
  ["lower doctype", "<!doctype a><a/>", {"error":"unsupported-format: XML declarations"}],
  ["zero roots", "", {"error":"XML validation failed: {\"err\":{\"code\":\"InvalidXml\",\"msg\":\"Start tag expected.\",\"line\":1}}"}],
  ["whitespace only", "  \n", {"error":"XML validation failed: {\"err\":{\"code\":\"InvalidXml\",\"msg\":\"Start tag expected.\",\"line\":1}}"}],
  ["comment only", "<!--c-->", {"error":"XML validation failed: {\"err\":{\"code\":\"InvalidXml\",\"msg\":\"Start tag expected.\",\"line\":1}}"}],
  ["two roots", "<a/><b/>", {"error":"unsupported-format: XML root"}],
  ["text only", "hello", {"error":"XML validation failed: {\"err\":{\"code\":\"InvalidChar\",\"msg\":\"char 'h' is not expected.\",\"line\":1,\"col\":1}}"}],
  ["text after root", "<a/>tail", {"tree":{"name":"#document","attrs":{},"children":[{"name":"a","attrs":{},"children":[]}]}}],
  ["empty self-closing root", "<a/>", {"tree":{"name":"#document","attrs":{},"children":[{"name":"a","attrs":{},"children":[]}]}}],
  ["control char", "<a>\u0001</a>", {"tree":{"name":"#document","attrs":{},"children":[{"name":"a","attrs":{},"children":[{"name":"#text","attrs":{},"children":[],"text":"\u0001"}]}]}}],
  ["nul char", "<a>\u0000</a>", {"tree":{"name":"#document","attrs":{},"children":[{"name":"a","attrs":{},"children":[{"name":"#text","attrs":{},"children":[],"text":"\u0000"}]}]}}],
  ["control in attr", "<a x=\"\u0001\"/>", {"tree":{"name":"#document","attrs":{},"children":[{"name":"a","attrs":{"x":"\u0001"},"children":[]}]}}],
  ["unpaired surrogate", "<a>\ud800</a>", {"tree":{"name":"#document","attrs":{},"children":[{"name":"a","attrs":{},"children":[{"name":"#text","attrs":{},"children":[],"text":"\ud800"}]}]}}],
  ["FFFE", "<a>￾</a>", {"tree":{"name":"#document","attrs":{},"children":[{"name":"a","attrs":{},"children":[{"name":"#text","attrs":{},"children":[],"text":"￾"}]}]}}],
  ["num entity x0", "<a>&#x0;</a>", {"error":"Invalid XML numeric character reference: &#x0; (U+0)"}],
  ["num entity D800", "<a>&#xD800;</a>", {"error":"Invalid XML numeric character reference: &#xD800; (U+D800)"}],
  ["num entity dec 0", "<a>&#0;</a>", {"error":"Invalid XML numeric character reference: &#0; (U+0)"}],
  ["num entity in attr", "<a x=\"&#x1;\"/>", {"error":"Invalid XML numeric character reference: &#x1; (U+1)"}],
  ["num entity valid", "<a>&#x41;&#66;</a>", {"tree":{"name":"#document","attrs":{},"children":[{"name":"a","attrs":{},"children":[{"name":"#text","attrs":{},"children":[],"text":"&#x41;&#66;"}]}]}}],
  ["undefined entity", "<a>&foo;</a>", {"tree":{"name":"#document","attrs":{},"children":[{"name":"a","attrs":{},"children":[{"name":"#text","attrs":{},"children":[],"text":"&foo;"}]}]}}],
  ["html entity nbsp", "<a>&nbsp;</a>", {"tree":{"name":"#document","attrs":{},"children":[{"name":"a","attrs":{},"children":[{"name":"#text","attrs":{},"children":[],"text":"&nbsp;"}]}]}}],
  ["bare ampersand", "<a>a & b</a>", {"error":"XML validation failed: {\"err\":{\"code\":\"InvalidChar\",\"msg\":\"char '&' is not expected.\",\"line\":1,\"col\":6}}"}],
  ["lt in attr", "<a x=\"<\"/>", {"tree":{"name":"#document","attrs":{},"children":[{"name":"a","attrs":{"x":"<"},"children":[]}]}}],
  ["amp lt cdata", "<a x=\"a&amp;b\">&lt;t&gt;<![CDATA[& raw]]></a>", {"tree":{"name":"#document","attrs":{},"children":[{"name":"a","attrs":{"x":"a&b"},"children":[{"name":"#text","attrs":{},"children":[],"text":"<t>"},{"name":"#cdata","attrs":{},"children":[],"text":"& raw"}]}]}}],
  ["comment before root", "<!--c--><a/>", {"tree":{"name":"#document","attrs":{},"children":[{"name":"#comment","attrs":{},"children":[],"text":"c"},{"name":"a","attrs":{},"children":[]}]}}],
  ["xml declaration", "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n<a/>", {"tree":{"name":"#document","attrs":{},"children":[{"name":"?xml","attrs":{"version":"1.0","encoding":"UTF-8","standalone":"yes"},"children":[{"name":"#text","attrs":{},"children":[],"text":""}]},{"name":"a","attrs":{},"children":[]}]}}],
  ["misplaced declaration", "<a/><?xml version=\"1.0\"?>", {"tree":{"name":"#document","attrs":{},"children":[{"name":"a","attrs":{},"children":[]},{"name":"?xml","attrs":{"version":"1.0"},"children":[{"name":"#text","attrs":{},"children":[],"text":""}]}]}}],
  ["BOM", "﻿<a/>", {"tree":{"name":"#document","attrs":{},"children":[{"name":"a","attrs":{},"children":[]}]}}],
  ["BOM with decl", "﻿<?xml version=\"1.0\"?><a/>", {"tree":{"name":"#document","attrs":{},"children":[{"name":"#text","attrs":{},"children":[],"text":"﻿"},{"name":"?xml","attrs":{"version":"1.0"},"children":[{"name":"#text","attrs":{},"children":[],"text":""}]},{"name":"a","attrs":{},"children":[]}]}}],
  ["bad name", "<1a/>", {"error":"XML validation failed: {\"err\":{\"code\":\"InvalidTag\",\"msg\":\"Tag '1a' is an invalid name.\",\"line\":1,\"col\":4}}"}],
  ["attr without value", "<a x/>", {"error":"XML validation failed: {\"err\":{\"code\":\"InvalidAttr\",\"msg\":\"boolean attribute 'x' is not allowed.\",\"line\":1,\"col\":4}}"}],
  ["attr unquoted", "<a x=1/>", {"error":"XML validation failed: {\"err\":{\"code\":\"InvalidAttr\",\"msg\":\"Attribute 'x' is without value.\",\"line\":1,\"col\":4}}"}],
  ["namespaced", "<x:r xmlns:x=\"u\" x:k=\"v\"><x:c/>t</x:r>", {"tree":{"name":"#document","attrs":{},"children":[{"name":"x:r","attrs":{"xmlns:x":"u","x:k":"v"},"children":[{"name":"x:c","attrs":{},"children":[]},{"name":"#text","attrs":{},"children":[],"text":"t"}]}]}}],
  ["mixed", "<a>t<b/>u</a>", {"tree":{"name":"#document","attrs":{},"children":[{"name":"a","attrs":{},"children":[{"name":"#text","attrs":{},"children":[],"text":"t"},{"name":"b","attrs":{},"children":[]},{"name":"#text","attrs":{},"children":[],"text":"u"}]}]}}],
  ["reserved tag #text", "<a><#text/></a>", {"error":"XML validation failed: {\"err\":{\"code\":\"InvalidTag\",\"msg\":\"Tag '#text' is an invalid name.\",\"line\":1,\"col\":10}}"}],
  ["reserved tag @attrs", "<a><@attrs/></a>", {"error":"XML validation failed: {\"err\":{\"code\":\"InvalidTag\",\"msg\":\"Tag '@attrs' is an invalid name.\",\"line\":1,\"col\":11}}"}],
  ["__proto__ tag", "<__proto__/>", {"error":"[SECURITY] Invalid name: \"__proto__\" is a reserved JavaScript keyword that could cause prototype pollution"}],
  ["constructor attr", "<a constructor=\"1\"/>", {"error":"[SECURITY] Invalid name: \"constructor\" is a reserved JavaScript keyword that could cause prototype pollution"}],
  ["dangerous name renamed", "<hasOwnProperty toString=\"1\"/>", {"tree":{"name":"#document","attrs":{},"children":[{"name":"__hasOwnProperty","attrs":{"__toString":"1"},"children":[]}]}}],
  ["unclosed comment", "<a><!-- x</a>", {"error":"XML validation failed: {\"err\":{\"code\":\"InvalidTag\",\"msg\":\"Unclosed tag 'a'.\",\"line\":1,\"col\":1}}"}],
  ["unclosed CDATA", "<a><![CDATA[x</a>", {"error":"XML validation failed: {\"err\":{\"code\":\"InvalidTag\",\"msg\":\"Unclosed tag 'a'.\",\"line\":1,\"col\":1}}"}],
  ["unclosed PI", "<a><?pi x</a>", {"error":"XML validation failed: {\"err\":{\"code\":\"InvalidTag\",\"msg\":\"Unclosed tag 'a'.\",\"line\":1,\"col\":1}}"}],
  ["numeric ref inside CDATA", "<a><![CDATA[&#x0;]]></a>", {"tree":{"name":"#document","attrs":{},"children":[{"name":"a","attrs":{},"children":[{"name":"#cdata","attrs":{},"children":[],"text":"&#x0;"}]}]}}],
  ["numeric ref inside comment", "<a><!--&#x0;--></a>", {"tree":{"name":"#document","attrs":{},"children":[{"name":"a","attrs":{},"children":[{"name":"#comment","attrs":{},"children":[],"text":"&#x0;"}]}]}}],
  ["ampersand before comment then NCR", "<a>&<!---->#0;</a>", {"error":"Invalid XML numeric character reference: &#0; (U+0)"}],
  ["numeric ref out of range", "<a>&#x110000;</a>", {"error":"Invalid XML numeric character reference: &#x110000; (U+110000)"}],
  ["CR LF text", "<a>x\r\ny</a>", {"tree":{"name":"#document","attrs":{},"children":[{"name":"a","attrs":{},"children":[{"name":"#text","attrs":{},"children":[],"text":"x\ny"}]}]}}],
  ["truncated self-close", "<a/", {"error":"readTagExp returned undefined at position 0. Context: \"<a/\""}],
  ["BOM then truncated self-close", "﻿<a/", {"error":"readTagExp returned undefined at position 0. Context: \"<a/\""}],
  ["BOM, declaration, truncated self-close", "﻿<?xml version=\"1.0\"?><a/", {"error":"readTagExp returned undefined at position 21. Context: \"<?xml version=\"1.0\"?><a/\""}],
  ["out-of-range ref inside CDATA", "<a><![CDATA[&#x110000;]]></a>", {"tree":{"name":"#document","attrs":{},"children":[{"name":"a","attrs":{},"children":[{"name":"#cdata","attrs":{},"children":[],"text":"&#x110000;"}]}]}}],
  ["comment-shaped attribute value with bad ref", "<a x=\"<!--&#x110000;-->\"/>", {"tree":{"name":"#document","attrs":{},"children":[{"name":"a","attrs":{"x":"<!--&#x110000;-->"},"children":[]}]}}],
  ["PI-shaped attribute value with surrogate ref", "<a x=\"<?p &#xD800;?>\"/>", {"tree":{"name":"#document","attrs":{},"children":[{"name":"a","attrs":{"x":"<?p ?>"},"children":[]}]}}],
  ["bad ref in XML declaration", "<?xml version=\"&#x110000;\"?><a/>", {"tree":{"name":"#document","attrs":{},"children":[{"name":"?xml","attrs":{"version":"&#x110000;"},"children":[{"name":"#text","attrs":{},"children":[],"text":""}]},{"name":"a","attrs":{},"children":[]}]}}],
  ['nesting at 100', nest(100), { tree: nestTree(100) }],
  ['nesting past 100', nest(102), { error: 'Maximum nested tags exceeded' }],
]

for (const [name, xml, expected] of battery) {
  test(`readTree: ${name}`, () => {
    let actual: Expected
    try { actual = { tree: readTree(xml) } } catch (error) { actual = { error: error instanceof Error ? error.message : String(error) } }
    expect(actual).toEqual(expected)
  })
}

test('invalid UTF-8 is refused by projectPackage', async () => {
  const f = (await hiddenFixtures()).find((f) => f.kind === 'xlsx')!, zip = await JSZip.loadAsync(f.withHidden)
  zip.file('customXml/bad.xml', new Uint8Array([0x3c, 0x61, 0x3e, 0xff, 0xfe, 0x3c, 0x2f, 0x61, 0x3e]))
  const pkg = await OfficePackage.load(await zip.generateAsync({ type: 'uint8array' }))
  const message = await rejectionMessage(projectPackage(pkg, 'xlsx', 'visible-only'))
  expect(message).toStartWith('unsupported-format: ')
  expect(message).toContain('utf-8')
})
