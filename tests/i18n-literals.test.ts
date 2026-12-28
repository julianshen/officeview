import { globSync, readFileSync } from 'node:fs'
import { describe, expect, it } from 'vitest'
import { interfaceLiterals, WAITING, WAITING_TEXT } from './helpers/interface-literals'

const found = (source: string) => interfaceLiterals('src/components/x.tsx', source).map((hit) => hit.text)

describe('reading a source file for interface text', () => {
  it.each([
    ['text between tags', 'const a = <p>Zoom</p>', ['Zoom']],
    ['text beside a value', 'const a = <p>{n} of many</p>', ['of many']],
    ['an accessible name', 'const a = <button aria-label="zoom" />', ['zoom']],
    ['a name chosen by a condition', 'const a = <button title={on ? "hide" : "show"} />', ['hide', 'show']],
    ['a name built from a value', 'const a = <i aria-valuetext={`page ${n}`} />', ['page ${n}']],
    ['a label in a list of commands', 'const a = [{ id: "fit", label: "fit" }]', ['fit']],
    ['a name set on an element', 'el.setAttribute("aria-label", "close")', ['close']],
    ['a name assigned to an element', 'el.ariaLabel = "close"; el.title = "open"', ['close', 'open']],
    ['a capitalised word', 'say("Copied")', ['Copied']],
    ['three words', 'say("page not found")', ['page not found']],
    ['a sentence with a value', 'say(`Copied ${n} cells`)', ['Copied ${n} cells']],
    ['a sentence that starts with a short form', 'say(`Couldn\'t ${what}`)', ["Couldn't ${what}"]],
    ['a sentence that starts with one letter or an abbreviation', 'say("A chart", "VBA source")', ['A chart', 'VBA source']],
    ['a word after a value', 'say(`${n} selected${more}`)', ['${n} selected${more}']],
    ['a word between values', 'say(`${i} of ${n}`)', ['${i} of ${n}']],
    ['what a class that is no error hands on', 'class Grid extends Base { constructor() { super("The sheet changed") } }', ['The sheet changed']],
    ['a message without a reason', 'const a = { message: "Sorting view" }', ['Sorting view']],
    ['a result chosen by a comparison', 'say(kind === "page" ? "Next page" : "Next slide")', ['Next page', 'Next slide']],
    ['a replacement for part of a text', 'keys.replace("+", "Copied")', ['Copied']],
    ['a sentence passed beside a key', 'log(e.key, "Copied to the clipboard")', ['Copied to the clipboard']],
    ['a sentence with a percentage', 'say("Copied 50% of the document")', ['Copied 50% of the document']],
    ['directions that are not keys', 'say(["Left", "Right"])', ['Left', 'Right']],
    ['a sentence behind a name', 'say(MACRO_NOTICE, LARGE_EXPORT_MESSAGE, COARSE_NOTICE)', ['MACRO_NOTICE', 'LARGE_EXPORT_MESSAGE', 'COARSE_NOTICE']],
  ])('finds %s', (_, source, texts) => { expect(found(source)).toEqual(texts) })

  it.each([
    ['imports', 'import { MACRO_NOTICE } from "A module name"; export * from "Another module name"; import("Some other module")'],
    ['console output', 'console.warn("Something went wrong", `Really ${x} wrong`)'],
    ['the message of an error', 'throw new SlideShowError("load-failed", "Slideshow could not load")'],
    ['what is thrown', 'throw refuse("not-ready", "The sheet changed; try again"); throw { message: "The sheet changed" }'],
    ['keys', 'if (e.key === "Enter" || "Escape" == e.key) go(); switch (e.key) { case "Tab": go() } ["Home"].includes(e.key)'],
    ['a key name passed beside a key', 'is(e.key, "Enter")'],
    ['a lone key name in a replacement', 'keys.replace("Control", "Ctrl").replaceAll("Meta", "Cmd")'],
    ['the message of a refusal', 'throw new ImportRefusal(code, "limit", `This file was not opened: ${message}`)'],
    ['the message of a diagnostic', 'addDiagnostic(doc, "x", "Large file opened"); debugDiagnostic(doc, "y", `Strict reader refused ${part}`)'],
    ['the message of a refusal beside its reason', 'const a = { kind: "refused", refusal: { reason: "invalid-rule", message: "Invalid sort command." } }'],
    ['the message of a refusal made by a helper', 'return localRefusal("invalid-rule", "The list has changed")'],
    ['the message of a diagnostic beside its code', 'fail(key, [{ code: "stale-source", message: late ? "Request was superseded" : "Request was cleared" }])'],
    ['the message of an error class', 'class NoCells extends Error { constructor(m) { super(`no-cells: ${m} has no cells here`) } }'],
    ['types', 'type A = "Enter now please"; let b: "Escape"'],
    ['classes and styles', 'const a = <p className="ov:flex ov:gap-2 ov:p-1" style={{ font: "12px Some Family", border: "1px solid red" }} />'],
    ['selectors and tags', 'el.closest("[data-ov-theme-root] .a > b"); el.tagName === "BUTTON"'],
    ['text that is only a value or a sign', 'const a = <p title={name}>{n} · 5 %</p>'],
    ['message ids', 't("core.showFailed", { n })'],
    ['ids', 'const a = <p data-testid="officeview-toolbar-placeholder" />; go("no-such-page", `late-place-ment:${n}`, `a-${n}-${m}-${o}`)'],
    ['media queries and style functions', 'matchMedia(`(resolution: ${n}dppx)`); q("(prefers-reduced-motion: reduce)", "var(--ov-radius-item)", `translate(${x}px, ${y}px)`)'],
    ['selector lists', 'el.closest("button, input, textarea, select")'],
    ['constants', 'fetch(url, "GET"); fn("SUM", "A1:B2", `row${n}`)'],
    ['compared strings', 'if (kind === "Slide Master") go(); switch (kind) { case "Title Slide": go() }'],
    ['lists of key names', 'new Set(["ArrowUp", "Up", "n", " "]); new Set(["Shift", "Fn"]); keyboard.lock(["Escape"])'],
    ['names looked up in a table', 'const a = <p title={names["fit"]} />'],
  ])('skips %s', (_, source) => { expect(found(source)).toEqual([]) })

  it('gives the line', () => { expect(interfaceLiterals('src/components/x.tsx', '\n\nsay("Copied")')).toEqual([{ line: 3, text: 'Copied' }]) })
})

describe('the interface', () => {
  // The controller has no interface: it answers a host or an assistant, and its errors stay in English as Error.message does.
  const files = globSync(['src/components/**/*.{ts,tsx}', 'src/slideshow/{player,presenter}/**/*.{ts,tsx}', 'packages/assistant/src/ui/**/*.{ts,tsx}'])
    .map((f) => f.replace(/\\/g, '/')).filter((f) => !f.startsWith('src/components/controller/')).sort()
  const hits = new Map(files.map((file) => [file, interfaceLiterals(file, readFileSync(file, 'utf8'))]))

  it('is read in full', () => {
    for (const dir of ['src/components/', 'src/slideshow/player/', 'src/slideshow/presenter/', 'packages/assistant/src/ui/']) expect(files.some((f) => f.startsWith(dir)), dir).toBe(true)
  })
  it('has no untranslated text outside the files and sentences still waiting', () => {
    expect(files.filter((f) => !WAITING.includes(f)).flatMap((f) => hits.get(f)!.filter((hit) => !WAITING_TEXT[f]?.includes(hit.text)).map((hit) => `${f}:${hit.line}  ${hit.text}`))).toEqual([])
  })
  it('has every sentence still waiting, in a file that is otherwise done', () => {
    expect(Object.keys(WAITING_TEXT).filter((f) => WAITING.includes(f))).toEqual([])
    expect(Object.entries(WAITING_TEXT).flatMap(([f, texts]) => texts.filter((text) => !hits.get(f)?.some((hit) => hit.text === text)).map((text) => `${f}  ${text}`))).toEqual([])
  })
  it('waits only for pivot text in the sheet viewer', () => {
    const texts = WAITING_TEXT['src/components/xlsx/InteractiveSheetDoc.tsx']!
    expect(texts.filter((text) => !/pivot|slicer|timeline|date field|saved values|Value field|Its columns|Already (?:expanded|collapsed)/i.test(text))).toEqual([])
  })
  it('has some in every file still waiting', () => {
    expect(WAITING.filter((f) => !hits.get(f)?.length)).toEqual([])
  })
})
