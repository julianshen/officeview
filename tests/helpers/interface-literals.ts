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

  const isErrorClass = (node: ts.Node) => {
    const owner = ts.findAncestor(node, ts.isClassLike)
    return Boolean(owner?.heritageClauses?.some((clause) => clause.types.some((type) => /Error$/.test(type.expression.getText(tree)))))
  }

  /** `spoken`: inside something a reader sees or hears, where any word counts. */
  const visit = (node: ts.Node, spoken: boolean): void => {
    const inside = (child: ts.Node | undefined, now = spoken) => { if (child) visit(child, now) }
    if (ts.isImportDeclaration(node) || ts.isExportDeclaration(node) || ts.isTypeNode(node)) return
    if (ts.isJsxText(node)) { const text = node.text.replace(/\s+/g, ' ').trim(); if (WORD.test(text)) add(node, text); return }
    if (ts.isJsxAttribute(node)) { if (!STYLED.has(nameOf(node.name))) inside(node.initializer, SPOKEN.has(nameOf(node.name))); return }
    if (ts.isPropertyAssignment(node)) { inside(node.initializer, SPOKEN.has(nameOf(node.name))); return }
    // A refusal's message, and a diagnostic's beside its code, are in English like `Error.message`; `sheetWords.ts` words them for a reader.
    if (ts.isObjectLiteralExpression(node) && node.properties.some((p) => /^(?:reason|code)$/.test(nameOf(p.name)))) { node.properties.forEach((p) => { if (nameOf(p.name) !== 'message') inside(p) }); return }
    // `Error.message` and diagnostics stay in English; `src/i18n/load.ts` words an error for a reader.
    if (ts.isThrowStatement(node)) return
    if (ts.isNewExpression(node) && /(?:Error|^ImportRefusal)$/.test(node.expression.getText(tree))) return
    if (ts.isCallExpression(node)) {
      const callee = node.expression, args = node.arguments
      if (callee.kind === ts.SyntaxKind.ImportKeyword || /^console\./.test(callee.getText(tree))) return
      if (/^(?:(?:add|debug)Diagnostic|localRefusal)$/.test(callee.getText(tree))) return
      if (callee.kind === ts.SyntaxKind.SuperKeyword && isErrorClass(node)) return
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
  'src/components/xlsx/MacroSheet.tsx',
  'src/components/xlsx/pivot/PivotButtonLayer.tsx',
  'src/components/xlsx/pivot/PivotFieldList.tsx',
  'src/components/xlsx/pivot/PivotFieldMenu.tsx',
  'src/components/xlsx/pivot/PivotGroupDialog.tsx',
  'src/components/xlsx/pivot/PivotPageMenu.tsx',
  'src/components/xlsx/pivot/PivotValueSettingsDialog.tsx',
  'src/components/xlsx/pivot/SlicerLayer.tsx',
  'src/components/xlsx/pivot/TimelineLayer.tsx',
  'src/components/xlsx/pivot/pivotClient.ts',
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

/** Single sentences not yet translated, in files that are otherwise done. Each stage takes its own out. */
export const WAITING_TEXT: Readonly<Record<string, readonly string[]>> = {
  'src/components/xlsx/InteractiveSheetDoc.tsx': [
    'Shows its saved value: it reads a changed pivot table in a way the viewer cannot recalculate.',
    'May be out of date: it reads a changed pivot table, and recalculating it would take too long.',
    'The pivot table\'s fitted column widths were kept: not enough memory to lay the sheet out again (main memory budget).',
    'Some charts that depend on this pivot may still show saved values.',
    'Some formulas that depend on this pivot may still show saved values.',
    'This slicer field does not match its pivot cache.',
    'This pivot cannot be opened for a slicer change.',
    'This slicer field has an unsupported item mapping.',
    'This pivot field has an overlapping filter that the slicer cannot safely replace.',
    'This slicer field has a report-filter selection that the slicer cannot safely replace.',
    'This timeline does not match its pivot cache.',
    'This pivot cannot be opened for a timeline change.',
    'This timeline has an ambiguous date-field mapping and is not available.',
    'This timeline date field has an incomplete or unsupported item mapping.',
    'Date timelines in a 1904-date-system workbook are not available yet.',
    'This date field has hidden items that the timeline cannot safely replace.',
    'This date field has an overlapping filter that the timeline cannot safely replace.',
    'This date field already has a filter that the timeline cannot safely replace.',
    'The saved timeline selection does not match a safely identifiable date filter.',
    'This date field has a report-filter selection that the timeline cannot safely replace.',
    'Formulas outside this pivot may still show saved values (paged workbook).',
    'Formulas outside this pivot still show saved values (this workbook shows saved formula values only).',
    'Some formulas still show saved values because their pivot reference is unsupported.',
    'Some formulas that depend on a pivot may be out of date: recalculating them would take too long.',
    'Printing shows the pivot, and the values that depend on it, as saved.',
    'Printing shows the pivot as saved.',
    'Pivot fields',
    'Value field settings…',
    'Value field settings',
    'Already expanded.',
    'Already collapsed.',
    '${over.model.caption ?? over.model.name} slicer, Alt+Down to open',
    '${over.model.caption ?? over.model.name} timeline, Alt+Down to open',
    'Pivot table field',
    'Its columns were not fitted: not enough memory to measure them or lay the sheet out again (main memory budget).',
    'Its columns were not fitted: the fitted widths cannot be represented beside this sheet\'s sizes.',
  ],
}
