/** Finds English in interface code that should come from a message table. */
import ts from 'typescript'

/** Attributes, properties and element fields that a reader sees or hears. */
const SPOKEN = new Set(['aria-label', 'title', 'placeholder', 'label', 'alt', 'aria-description', 'aria-valuetext', 'aria-roledescription', 'ariaLabel', 'ariaDescription', 'ariaValueText', 'ariaRoleDescription'])
/** English sentences behind a name. */
const NAMED = new Set(['MACRO_NOTICE', 'LARGE_EXPORT_MESSAGE', 'COARSE_NOTICE'])
const STYLED = new Set(['className', 'class', 'style'])

/** Calls whose first argument is a selector or a media query. */
const QUERIES = new Set(['closest', 'matches', 'querySelector', 'querySelectorAll', 'matchMedia'])
const COMPARISONS = new Set([ts.SyntaxKind.EqualsEqualsToken, ts.SyntaxKind.EqualsEqualsEqualsToken, ts.SyntaxKind.ExclamationEqualsToken, ts.SyntaxKind.ExclamationEqualsEqualsToken])
/** Names of keys; the older names also read as words, so a list of keys has at least one of the first kind. */
const KEY = /^(?:Arrow(?:Up|Down|Left|Right)|Enter|Escape|Tab|Page(?:Up|Down)|Backspace|Shift|Control|Alt|Meta)$/
const OLD_KEY = /^(?:.|Up|Down|Left|Right|Esc|Spacebar|Home|End|Delete|CapsLock|AltGraph|Fn|OS)$/
/** A key as a tooltip writes it. */
const SHOWN_KEY = /^(?:Ctrl|Cmd)$/
const isKeyList = (names: string[]) => names.some((n) => KEY.test(n)) && names.every((n) => KEY.test(n) || OLD_KEY.test(n))

const isKeyName = (name: string) => KEY.test(name) || OLD_KEY.test(name) || SHOWN_KEY.test(name)

const WORD = /\p{L}{2,}/u
const CSS = /[{}[\]<>;=]|\b[\w-]+:[\w-]|\d(?:px|em|rem)|(?:^|\s)[.#][\w-]|--\w|\b(?:translate|var)\(|^\([a-z-]+: /
/** A share of a width. Beside three words it is part of a sentence. */
const CSS_PERCENT = /\d%/
const THREE_WORDS = /\p{L}{2,}[\p{P}]*(?:\s+[\p{P}]*\p{L}[\p{L}'’-]*[\p{P}]*){2,}/u
/** Stands for a value in a template: neither a letter nor a space. */
const VALUE = '\u0000'
/** A capitalised first word, three words, or in a template a word set off by a space. */
const isSentence = (text: string) => !CSS.test(text) && (!CSS_PERCENT.test(text) || THREE_WORDS.test(text)) && (
  /^\p{Lu}(?:[\p{Ll}'’]*\p{Ll}(?=$|[\s.,:;!?…])|[\p{L}'’]*[.,:;!?…]?\s)/u.test(text) && WORD.test(text)
  || THREE_WORDS.test(text)
  || text.includes(VALUE) && /\s\p{L}{2,}(?=$|\s|\0)|(?:^|\0)\p{L}{2,}\s/u.test(text))

export function interfaceLiterals(file: string, source: string): { line: number; text: string }[] {
  const tree = ts.createSourceFile(file, source, ts.ScriptTarget.Latest, true, file.endsWith('x') ? ts.ScriptKind.TSX : ts.ScriptKind.TS)
  const found: { line: number; text: string }[] = []
  const add = (node: ts.Node, text: string) => found.push({ line: tree.getLineAndCharacterOfPosition(node.getStart(tree)).line + 1, text })
  const nameOf = (name: ts.Node | undefined) => name && (ts.isIdentifier(name) || ts.isStringLiteral(name) || ts.isJsxNamespacedName(name)) ? name.getText(tree).replace(/^['"]|['"]$/g, '') : ''
  const isKey = (node: ts.Expression) => ts.isPropertyAccessExpression(node) && node.name.text === 'key'
  const isString = (node: ts.Node): node is ts.StringLiteral | ts.NoSubstitutionTemplateLiteral => ts.isStringLiteral(node) || ts.isNoSubstitutionTemplateLiteral(node)

  /** `spoken`: inside something a reader sees or hears, where any word counts. */
  const visit = (node: ts.Node, spoken: boolean): void => {
    const inside = (child: ts.Node | undefined, now = spoken) => { if (child) visit(child, now) }
    if (ts.isImportDeclaration(node) || ts.isExportDeclaration(node) || ts.isTypeNode(node)) return
    if (ts.isJsxText(node)) { const text = node.text.replace(/\s+/g, ' ').trim(); if (WORD.test(text)) add(node, text); return }
    if (ts.isJsxAttribute(node)) { if (!STYLED.has(nameOf(node.name))) inside(node.initializer, SPOKEN.has(nameOf(node.name))); return }
    if (ts.isPropertyAssignment(node)) { inside(node.initializer, SPOKEN.has(nameOf(node.name))); return }
    // `Error.message` and diagnostics stay in English; `src/i18n/load.ts` words an error for a reader.
    if (ts.isNewExpression(node) && /(?:Error|^ImportRefusal)$/.test(node.expression.getText(tree))) return
    if (ts.isCallExpression(node)) {
      const callee = node.expression, args = node.arguments
      if (callee.kind === ts.SyntaxKind.ImportKeyword || /^console\./.test(callee.getText(tree))) return
      if (/^(?:add|debug)Diagnostic$/.test(callee.getText(tree))) return
      const method = ts.isPropertyAccessExpression(callee) ? callee.name.text : callee.getText(tree)
      if (ts.isPropertyAccessExpression(callee) && callee.name.text === 'setAttribute' && args[0] && ts.isStringLiteral(args[0])) { inside(args[1], SPOKEN.has(args[0].text)); return }
      const takesKeys = args.some(isKey) || method === 'replace' || method === 'replaceAll'
      const list = ts.isPropertyAccessExpression(callee) && ts.isArrayLiteralExpression(callee.expression) ? callee.expression.elements : undefined
      if (!(takesKeys && list?.every((e) => isString(e) && isKeyName(e.text)))) inside(callee)
      args.forEach((arg, i) => { if ((i > 0 || !QUERIES.has(method)) && !(takesKeys && isString(arg) && isKeyName(arg.text))) inside(arg, false) })
      return
    }
    if (ts.isBinaryExpression(node)) {
      const { left, right, operatorToken } = node
      if (operatorToken.kind === ts.SyntaxKind.EqualsToken) { inside(left, false); inside(right, ts.isPropertyAccessExpression(left) && SPOKEN.has(left.name.text)); return }
      if (COMPARISONS.has(operatorToken.kind)) { for (const side of [left, right]) if (!isString(side)) inside(side, false); return }
    }
    if (ts.isConditionalExpression(node)) { inside(node.condition, false); inside(node.whenTrue); inside(node.whenFalse); return }
    if (ts.isCaseClause(node)) { node.statements.forEach((s) => inside(s)); return }
    if (ts.isElementAccessExpression(node)) { inside(node.expression, false); inside(node.argumentExpression, false); return }
    if (ts.isArrayLiteralExpression(node) && isKeyList(node.elements.map((e) => ts.isStringLiteral(e) ? e.text : ''))) return
    if (ts.isIdentifier(node) && NAMED.has(node.text)) { add(node, node.text); return }
    if (isString(node)) { if (spoken ? WORD.test(node.text) : isSentence(node.text)) add(node, node.text); return }
    if (ts.isTemplateExpression(node)) {
      const words = [node.head.text, ...node.templateSpans.map((span) => span.literal.text)]
      if (spoken ? words.some((w) => WORD.test(w)) : isSentence(words.join(VALUE))) add(node, node.getText(tree).slice(1, -1))
      node.templateSpans.forEach((span) => inside(span.expression, false))
      return
    }
    ts.forEachChild(node, (child) => visit(child, spoken))
  }
  visit(tree, false)
  return found
}

/** The files not yet translated. Each stage takes its own off; the list is empty after stage 5. */
export const WAITING: readonly string[] = [
  'packages/assistant/src/ui/OfficeAssistant.tsx',
  'packages/assistant/src/ui/Pencil.tsx',
  'packages/assistant/src/ui/ShowCallout.tsx',
  'packages/assistant/src/ui/StepLine.tsx',
  'packages/assistant/src/ui/session.ts',
  'packages/assistant/src/ui/steps.ts',
  'src/components/MacroPanel.tsx',
  'src/components/MacroSource.tsx',
  'src/components/largeSource.ts',
  'src/components/paged/FindInspector.tsx',
  'src/components/paged/MoreMenu.tsx',
  'src/components/paged/PageCharts.tsx',
  'src/components/paged/PagedChrome.tsx',
  'src/components/paged/PagedStatus.tsx',
  'src/components/paged/PagedToolbar.tsx',
  'src/components/paged/Spine.tsx',
  'src/components/paged/printDocument.ts',
  'src/components/remote/RemoteDocView.tsx',
  'src/components/remote/RemotePrint.tsx',
  'src/components/remote/RemoteText.tsx',
  'src/components/remote/textUnavailable.ts',
  'src/components/ui/appearance.tsx',
  'src/components/ui/chrome.tsx',
  'src/components/viewerControls.tsx',
  'src/components/xlsx/ConditionEditor.tsx',
  'src/components/xlsx/FilterDropdown.tsx',
  'src/components/xlsx/GridHeaders.tsx',
  'src/components/xlsx/GridSemantics.tsx',
  'src/components/xlsx/InteractiveSheetDoc.tsx',
  'src/components/xlsx/MacroSheet.tsx',
  'src/components/xlsx/SheetNavigator.tsx',
  'src/components/xlsx/SheetTabs.tsx',
  'src/components/xlsx/SortDialog.tsx',
  'src/components/xlsx/ViewerStatus.tsx',
  'src/components/xlsx/controlUi.ts',
  'src/components/xlsx/controlsClient.ts',
  'src/components/xlsx/formatPresentation.ts',
  'src/components/xlsx/pivot/PivotButtonLayer.tsx',
  'src/components/xlsx/pivot/PivotFieldList.tsx',
  'src/components/xlsx/pivot/PivotFieldMenu.tsx',
  'src/components/xlsx/pivot/PivotGroupDialog.tsx',
  'src/components/xlsx/pivot/PivotPageMenu.tsx',
  'src/components/xlsx/pivot/PivotValueSettingsDialog.tsx',
  'src/components/xlsx/pivot/SlicerLayer.tsx',
  'src/components/xlsx/pivot/TimelineLayer.tsx',
  'src/components/xlsx/pivot/pivotClient.ts',
  'src/components/xlsx/sheetCharts.tsx',
  'src/components/xlsx/sheetResize.tsx',
  'src/components/xlsx/sheetTiles.ts',
  'src/components/xlsx/streamControls.ts',
  'src/components/xlsx/streamWorkbook.ts',
  'src/components/xlsx/viewerControlsClient.ts',
  'src/components/xlsx/workerViewport.ts',
  'src/slideshow/player/a11y.tsx',
  'src/slideshow/player/corner-menu.ts',
  'src/slideshow/player/links.ts',
  'src/slideshow/player/session.ts',
  'src/slideshow/player/stage.ts',
  'src/slideshow/player/surface.tsx',
  'src/slideshow/presenter/PresenterView.tsx',
  'src/slideshow/presenter/diagnostics.tsx',
  'src/slideshow/presenter/grid.tsx',
  'src/slideshow/presenter/notes.tsx',
  'src/slideshow/presenter/placement.ts',
  'src/slideshow/presenter/preview.ts',
  'src/slideshow/presenter/screens.ts',
  'src/slideshow/presenter/window.ts',
]
