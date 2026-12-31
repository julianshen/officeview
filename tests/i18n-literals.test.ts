import { globSync, readFileSync } from 'node:fs'
import { describe, expect, it } from 'vitest'
import { pivotNotice } from '../src/components/xlsx/pivot/pivotWords'
import { interfaceLiterals, WAITING } from './helpers/interface-literals'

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

/** These refuse a pivot, slicer or timeline change with an English sentence, which `pivotNotice` words for a reader. */
const REFUSES = ['src/components/xlsx/InteractiveSheetDoc.tsx', 'src/components/xlsx/pivot/PivotButtonLayer.tsx', 'src/components/xlsx/pivot/PivotValueSettingsDialog.tsx', 'src/components/xlsx/pivot/pivotClient.ts']
/** Not for a reader as they stand: parts of a refusal, the technical names of a macro's faults, which `macroRun.fault` puts in a sentence, names a document keeps, format codes beside the formats `FORMAT_NAMES` names, a show's diagnostics and their parts, what the assistant's tools tell a model, and parts of message ids. */
const KEPT: Readonly<Record<string, readonly string[]>> = {
  'src/components/xlsx/MacroSheet.tsx': ['MacroUnsupportedError (formula chain)', 'MacroUnsupportedError (missing or ambiguous button binding)'],
  'src/components/xlsx/pivot/PivotButtonLayer.tsx': ['it could not be opened'],
  'src/components/xlsx/pivot/pivotClient.ts': ["Pivot table ${String(def?.name ?? '').slice(0, 128)}"],
  'src/components/xlsx/pivot/PivotValueSettingsDialog.tsx': ['${PIVOT_FUNCTION_NAMES[fn] ?? fn} of ${fieldName}', 'General', 'yyyy-mm-dd', '#,##0;[Red](#,##0)', '#,##0.00;[Red](#,##0.00)', 'Accounting', 'Text (@)'],
  'src/slideshow/media/player.ts': ['the effect runs silent', 'the poster stays', 'The ${st.node.kind} on shape ${st.spid} has no media part', 'behaviour ${n.ctn.id}', 'the show continues', '"Click to play" is offered and the show continues',
    "Full-screen video plays at its shape's position", 'The browser refused to play this ${st.node.kind} again (${String((e as { name?: unknown })?.name ?? e)})', 'cmd "${text}" targets no media node', 'cmd "${text}" is not supported'],
  'src/slideshow/player/links.ts': ["scheme ${protocol || 'invalid'}"],
  'src/slideshow/player/stage.ts': ['the first slide enters from black', 'the slide before it is not resident', 'the slide is at the ${level} rung', 'the compositor is lost'],
  'src/slideshow/presenter/preview.ts': ['Presenter View runs at device pixel ratio ${String(granted.dpr)} instead of ${String(first.dpr)}: the workspace could not hold the larger backing store',
    'The Presenter View surface is a placeholder: the workspace could not hold the mirror at any device pixel ratio', 'The Presenter View surface is a placeholder: the workspace could not hold the preview at any device pixel ratio',
    'Presenter View work lease refused: the surfaces are disposed', 'Presenter View is disposed: no all-slides thumbnail is leased', 'Presenter View could not lease the all-slides thumbnail for slide ${String(i)}'],
  'packages/assistant/src/ui/session.ts': ['This turn has ended (it finished or the person pressed Stop), so the call did nothing.'],
  'packages/assistant/src/ui/steps.ts': ['Page', 'Slide', 'Named', 'Any', 'Sheet', 'Range'],
  'src/stream/remote/show.ts': ['${Math.max(12, Math.round(canvas.height / 24))}px sans-serif'],
}
/** Whether a sentence, with a sample for each of its values, has a message of its own. */
const worded = (sentence: string) => !pivotNotice(sentence.replace(/\$\{[^}]*\}/g, '1')).id.startsWith('pivot.failed:')

describe('the interface', () => {
  // The controller has no interface: it answers a host or an assistant, and its errors stay in English as Error.message does.
  const files = globSync(['src/components/**/*.{ts,tsx}', 'src/slideshow/{player,presenter,media}/**/*.{ts,tsx}', 'src/stream/remote/show.ts', 'packages/assistant/src/ui/**/*.{ts,tsx}'])
    .map((f) => f.replace(/\\/g, '/')).filter((f) => !f.startsWith('src/components/controller/') && !f.startsWith('packages/assistant/src/ui/i18n/')).sort()
  const hits = new Map(files.map((file) => [file, interfaceLiterals(file, readFileSync(file, 'utf8'))]))

  it('is read in full', () => {
    for (const dir of ['src/components/', 'src/slideshow/player/', 'src/slideshow/presenter/', 'packages/assistant/src/ui/']) expect(files.some((f) => f.startsWith(dir)), dir).toBe(true)
  })
  it('has no untranslated text outside the files still waiting', () => {
    expect(files.filter((f) => !WAITING.includes(f)).flatMap((f) => hits.get(f)!.filter((hit) => !(REFUSES.includes(f) && worded(hit.text)) && !KEPT[f]?.includes(hit.text)).map((hit) => `${f}:${hit.line}  ${hit.text}`))).toEqual([])
  })
  it('knows every sentence of the slicer and timeline controllers', () => {
    const file = 'src/xlsx/pivots/slicers/controller.ts', sentences = interfaceLiterals(file, readFileSync(file, 'utf8')).map((hit) => hit.text)
    expect(sentences.length).toBeGreaterThan(12)
    expect(sentences.filter((text) => !worded(text))).toEqual([])
  })
  it('has some in every file still waiting', () => {
    expect(WAITING.filter((f) => !hits.get(f)?.length)).toEqual([])
  })
})
