/** The checked math tree `parse` produces and layout (stage 2) consumes. */
export type MathRow = MathNode[]

export type RunStyle = {
  scr: 'roman' | 'script' | 'fraktur' | 'double-struck' | 'sans-serif' | 'monospace'
  /** Absent: layout decides by character class (letters italic, digits and operators upright). */
  sty?: 'p' | 'b' | 'i' | 'bi'
  nor: boolean
  lit: boolean
  aln: boolean
  brk?: { alnAt?: number }
}

/** Properties of an embedded Word run (`w:r` inside math). */
export type WordRunProps = { font?: string; bold?: boolean; italic?: boolean; sizeHalfPt?: number; color?: string }

export type MathNode =
  | { kind: 'run'; text: string; style: RunStyle; word?: WordRunProps }
  | { kind: 'frac'; type: 'bar' | 'skw' | 'lin' | 'noBar'; num: MathRow; den: MathRow }
  | { kind: 'sSup'; base: MathRow; sup: MathRow }
  | { kind: 'sSub'; base: MathRow; sub: MathRow }
  | { kind: 'sSubSup'; alnScr: boolean; base: MathRow; sub: MathRow; sup: MathRow }
  | { kind: 'sPre'; sub: MathRow; sup: MathRow; base: MathRow }
  | { kind: 'rad'; degHide: boolean; deg: MathRow; base: MathRow }
  | { kind: 'd'; begChr: string; sepChr: string; endChr: string; grow: boolean; shp: 'centered' | 'match'; items: MathRow[] }
  | { kind: 'nary'; chr: string; limLoc?: 'undOvr' | 'subSup'; grow: boolean; subHide: boolean; supHide: boolean; sub: MathRow; sup: MathRow; base: MathRow }
  | { kind: 'func'; name: MathRow; base: MathRow }
  | { kind: 'acc'; chr: string; base: MathRow }
  | { kind: 'bar'; pos: 'top' | 'bot'; base: MathRow }
  | { kind: 'box'; opEmu: boolean; noBreak: boolean; diff: boolean; aln: boolean; brk?: { alnAt?: number }; base: MathRow }
  | { kind: 'borderBox'; hideTop: boolean; hideBot: boolean; hideLeft: boolean; hideRight: boolean; strikeH: boolean; strikeV: boolean; strikeBLTR: boolean; strikeTLBR: boolean; base: MathRow }
  | { kind: 'groupChr'; chr: string; pos: 'top' | 'bot'; vertJc: 'top' | 'bot'; base: MathRow }
  | { kind: 'limLow' | 'limUpp'; base: MathRow; lim: MathRow }
  | { kind: 'm'; baseJc: 'top' | 'center' | 'bottom'; plcHide: boolean; rSpRule: number; rSp: number; cGpRule: number; cGp: number; cSp: number; columns: { count: number; mcJc: 'left' | 'center' | 'right' }[]; rows: MathRow[][] }
  | { kind: 'eqArr'; baseJc: 'top' | 'center' | 'bottom'; maxDist: boolean; objDist: boolean; rSpRule: number; rSp: number; rows: MathRow[] }
  | { kind: 'phant'; show: boolean; zeroWid: boolean; zeroAsc: boolean; zeroDesc: boolean; transp: boolean; base: MathRow }

/** `oMath` has exactly one equation; `oMathPara` has one per `m:oMath`. `jc` absent: the context (or `defJc`) decides. */
export type MathTree = { kind: 'oMath' | 'oMathPara'; jc?: 'left' | 'right' | 'center' | 'centerGroup'; equations: MathRow[] }

export type ParseRefusal = { refused: true; reason: string; detail: string }
