// Independent worksheet controls. Only literal inputs and the formulas below can
// enter the generated XLSX. No VBA or cached output is copied. All formulas are defined here.
import { controlBook, readControlBook } from './vba-control-book'
import { VBA_CASES, type VbaCase } from '../tests/helpers/vba-cases'
import { BUSINESS_CASES } from '../tests/helpers/vba-business-cases'
import { expandedSuite, suite } from './vba-reference'
import { digest } from './excel-precision-grid'

type Value = string | boolean | number
type Formulas = Record<string, string>
const sum = 'ROUND(SUM(A2:A4),4)'
const match = { D2: 'MATCH(C2,A2:A5,0)', E2: 'VLOOKUP(C2,A2:B5,2,FALSE)' }
const totals = {
  E2: 'SUMIF(A2:A5,D2,B2:B5)', F2: 'COUNTIF(A2:A5,D2)',
  G2: 'SUMIFS(B2:B5,A2:A5,D2,C2:C5,"Paid",B2:B5,">0")',
  H2: 'COUNTIFS(A2:A5,D2,C2:C5,"Paid",B2:B5,">0")',
}
const stats = {
  E2: 'AVERAGEIF(A2:A5,D2,B2:B5)', F2: 'AVERAGEIFS(B2:B5,A2:A5,D2,C2:C5,"Paid",B2:B5,">0")',
  G2: '_xlfn.MINIFS(B2:B5,A2:A5,D2,C2:C5,"Paid")', H2: '_xlfn.MAXIFS(B2:B5,A2:A5,D2)',
}
const price = { E2: 'INDEX(B2:B5,MATCH(D2,C2:C5,0))', F2: '_xlfn.XLOOKUP(D2,C2:C4,A2:A4,0,0,1)' }
const weighted = { C2: 'SUMPRODUCT(A2:A5,B2:B5)', D2: 'C2/SUM(B2:B5)' }
const rounds = { C2: 'ROUND(A2,B2)', D2: 'ROUNDUP(A2,B2)', E2: 'ROUNDDOWN(A2,B2)' }
const summary = { B2: 'AVERAGE(A2:A5)', C2: 'MIN(A2:A5)', D2: 'MAX(A2:A5)', E2: 'COUNT(A2:A5)' }

// Fixed-scale money cases. At a half-cent choose the even neighbor.
// The inputs here are exact to at most four decimal places.
function cents(x: string) {
  const n = 'ROUND((' + x + ')*100,2)'
  return 'IF(MOD(ABS(' + n + '),1)=0.5,ROUND((' + n + ')/2,0)*2/100,ROUND(' + n + ',0)/100)'
}
function formulas(c: VbaCase): Formulas {
  switch (c.workflow) {
    case 'B1': return { B2: 'IF(OR(EXACT(A2,"A"),EXACT(A2,"B")),"Ground","Review")' }
    case 'B2': return { B2: 'IF(A2<90,"Under",IF(A2>110,"Over","Range"))', C2: 'P2+1' }
    case 'B3': {
      let stop = '7'
      for (let i = 6; i >= 2; i--) stop = 'IF(EXACT(A' + i + ',"stop"),' + i + ',' + stop + ')'
      const f: Formulas = { D2: 'COUNTIF(B2:B6,"Done")', E2: stop }
      for (let i = 2; i <= 6; i++) {
        f['B' + i] = 'IF(AND(' + i + '<E2,EXACT(A' + i + ',"ship")),"Done","Open")'
        f['C' + i] = 'IF(' + i + '<E2,' + i + ',0)'
      }
      return f
    }
    case 'F1': return { B2: 'IF(A2<10,0,IF(A2<=19,0.05,0.1))' }
    case 'F2': return { B2: 'IF(OR(A2=1,A2=2,A2=3),"Low",IF(AND(A2>=4,A2<=6),"Medium","Unrated"))' }
    case 'F3': return { C2: 'IF(A2=EXACT(B2,"True"),IF(A2,"True","False"),"Mismatch")' }
    case 'B4': return { C2: cents('A2*B2*IF(A2*B2>=1000,0.1,0.07)'), D2: 'ROUND(A2*B2+C2+15,2)', E2: 'ROUND(D2-50,2)' }
    case 'F4': return { B2: 'ROUND(' + cents('A2/8') + '-IF(ABS(A2)>=10,1,0),2)' }
    case 'B5': return { B2: 'ROUND(A2*1.8-2,4)', C2: 'ROUND(A2*1.6-2,4)', D2: 'ROUND(A2*2.4-2,4)' }
    case 'F5': {
      const net = cents('A2*IF(A2>=10,0.4,0.5)')
      const pct = c.formulas.C2 === 'Fee(A2)' ? '10' : 'B2'
      return { C2: 'ROUND(' + net + '+' + cents(net + '*' + pct + '/100') + ',2)' }
    }
    case 'B6': return { C2: 'ROUND(MAX(0,A2-B2),4)', D2: 'MIN(A2,B2)' }
    case 'F6': return { B2: 'ROUND(A2-IF(A2>0,' + cents('A2*0.025') + ',0),4)' }
    case 'B7': return { C2: 'ROUND(A2-B2,4)', C3: 'ROUND(A3-B3,4)', C4: 'ROUND(A4-B4,4)' }
    case 'F7': return { B2: 'ROUND(A2*IF(A2<10,2.5,IF(A2<50,2.3,2.1)),4)' }
    case 'B8': return { C2: sum }
    case 'F8': return { B2: 'A2*(5+10+20)' }
    case 'B9': return { C2: 'ROUND(SUM(A3:A5),4)', D2: 'A2+1' }
    case 'F9': return { B2: 'A2*3+11' }
    case 'B10': {
      const due = 'EDATE(DATE(A2,B2,C2),1)'
      return { D2: 'YEAR(' + due + ')', E2: 'MONTH(' + due + ')', F2: 'DAY(' + due + ')' }
    }
    case 'F10': return { G2: 'DATE(D2,E2,F2)-DATE(A2,B2,C2)' }
    case 'B11': return { B2: 'A2+1', C2: 'A2' }
    case 'F11': return { B2: 'A2+1' }
    case 'B12': return { B2: 'ROUND(A2+A4,4)', C2: 'COUNT(A2,A4)' }
    case 'F12': return { B2: '3*A2+110' }
    case 'B13': return { C2: 'A2', C3: 'A3', C4: 'A4', D2: 'A2*B2', D3: 'A3*B3', D4: 'A4*B4' }
    case 'F13': return { C2: 'A2*B2', D2: 'C2/10', E2: 'SUM(C2:D2)' }
    case 'B14': return { B2: sum }
    case 'F14': return { B2: 'SUM(A2:A4)', C2: 'ROUND(B2*G2,2)', D2: 'B2+C2' }
    case 'B15': return { C2: 'ROUND(IF(D2>0,A2,0)+IF(D2>1,A3,0)+IF(D2>2,A4,0),4)',
      D2: 'IF(ISBLANK(A2),0,IF(ISBLANK(A3),1,IF(ISBLANK(A4),2,3)))', E2: 'COLUMNS(A2:G2)' }
    case 'F15': return { C2: 'ROUND(SUM(A2:A4)-B2,4)' }
    case 'F16': return { M2: 'A2*N2', M3: 'A3*N3', C2: 'SUM(M2:M3)', D2: 'C2+B2' }
    case 'B16': return { B2: 'A2', B3: 'A3', B4: 'A4', D2: 'ROWS(A2:A4)' }
    case 'F17': return { C2: 'ROUND(SUM(A2:A4)-D2,4)' }
    case 'B17': {
      const f: Formulas = { D2: 'MATCH(C2,A2:A5,0)+1', E2: 'IF(ISBLANK(A5),IF(ISBLANK(A4),IF(ISBLANK(A3),2,3),4),5)' }
      for (let i = 2; i <= 5; i++) f['B' + i] = 'IF(D2=' + i + ',"Sent","Hold")'
      return f
    }
    case 'F18': case 'F19': return { ...match, F2: 'E2+IF(D2=1,10,0)' }
    case 'B18': return match
    case 'B19': return totals
    case 'F20': return { ...totals, I2: 'E2-G2+F2-H2' }
    case 'B20': return stats
    case 'F21': return { ...stats, I2: 'E2+F2+H2-G2' }
    case 'B21': return price
    case 'F22': return { ...price, G2: 'E2-F2' }
    case 'B22': return weighted
    case 'F23': return { ...weighted, E2: 'ROUND(C2+D2,4)' }
    case 'B23': return rounds
    case 'F24': return { ...rounds, F2: 'ROUND(C2+D2-E2,4)' }
    case 'B24': return summary
    case 'F25': return { ...summary, F2: 'B2+D2-C2+E2' }
    // V47 controls compare final results for these inputs only. They model
    // business decisions independently of the macro's control flow.
    case 'B25': return { D2: 'UPPER(SUBSTITUTE(TRIM(A2)," ","-"))' }
    case 'B26': return { D2: 'IFERROR(IF(FIND("@",A2)>1,LOWER(RIGHT(A2,LEN(A2)-FIND("@",A2))),"Review"),"Review")' }
    case 'B27': return { D2: 'IF(LEN(A2)>4,"****"&RIGHT(A2,4),"Redacted")' }
    case 'B28': return { D2: 'SUBSTITUTE(UPPER(LEFT(A2,FIND("/",A2)-1))&MID(A2,FIND("/",A2),LEN(A2)),"/","-")' }
    case 'B29': return { D2: 'IF(OR(LEFT(A2,2)="JP",LEFT(A2,2)="TW"),"Pacific",IF(OR(LEFT(A2,2)="DE",LEFT(A2,2)="FR"),"Europe","Manual"))' }
    case 'B30': return { D2: 'MAX(0,B2-A2-C2)' }
    case 'B31': return { D2: 'ROUNDUP(A2/B2,0)' }
    case 'B32': return { D2: 'IF(A2>0,1,IF(B2>0,2,IF(C2>0,3,0)))' }
    case 'B33': return { D2: 'IFERROR(MATCH("Free",B2:C2,0)+1,IF(A2="Free",1,"Queue"))' }
    case 'B34': return { D2: 'IF(ABS(A2-B2)>C2,"Hold","Accept")' }
    case 'B35': return { D2: '"Lot-"&C2' }
    case 'B36': return { D2: '-SUMIF(A2:C2,"<0")' }
    case 'B37': return { D2: 'MATCH(MAX(A2:C2),A2:C2,0)' }
    case 'B38': return { D2: 'IF(C2="air",A2,IF(C2="sea",B2,NA()))' }
    case 'B39': return { D2: 'ROUND(MAX(0,A2-B2),4)' }
    case 'B40': return { D2: 'IF(AND(A2>B2,C2>=30),"Escalate","Monitor")' }
    case 'B41': return { D2: 'IF(B2=0,"No units",A2/B2)' }
    case 'B42': return { D2: 'ROUND(C2-SUM(A2:B2),4)' }
    case 'B43': return { D2: cents('A2*B2') }
    case 'B44': return { D2: 'IF(A2<0,A2,IF(SUM(A2:B2)<0,SUM(A2:B2),SUM(A2:C2)))' }
    case 'B45': return { D2: 'IF(EXACT(A2,"Unpaid"),0,IF(EXACT(B2,"Unpaid"),1,IF(EXACT(C2,"Unpaid"),2,3)))' }
    case 'B46': return { D2: 'DAY(EOMONTH(DATE(A2,B2,1),0))' }
    case 'B47': return { D2: 'IF(WEEKDAY(DATE(A2,B2,C2),2)>5,"Queue","Send")' }
    case 'B48': return { D2: 'YEAR(DATE(A2,B2+C2,1))*100+MONTH(DATE(A2,B2+C2,1))' }
    case 'B49': return { D2: 'IF(C2<=0,0,IF(B2<=0,1,IF(A2<=0,2,3)))' }
    case 'B50': return { D2: 'IF(EXACT(A2,"OK"),1,0)+IF(EXACT(B2,"OK"),2,0)+IF(EXACT(C2,"OK"),3,0)' }
    case 'F26': return { D2: 'ROUND(MIN(A2,40)*B2+MAX(0,A2-40)*C2,4)' }
    case 'F27': return { D2: 'A2+MIN(5,C2)-B2' }
    case 'F28': return { D2: 'MIN(A2,ROUND(B2*C2,4))' }
    case 'F29': return { D2: 'ROUND(MAX(A2-B2,0)*C2,4)' }
    case 'F30': return { D2: 'ROUND(IF(A2=5,B2/10+C2,IF(AND(A2>=3,A2<=4),B2/20,0)),4)' }
    case 'F31': return { D2: 'ROUNDUP(A2/B2,0)+C2' }
    case 'F32': return { D2: 'PRODUCT(A2:C2)' }
    case 'F33': return { D2: 'MAX(0,A2-B2)*C2' }
    case 'F34': return { D2: 'CHOOSE(A2,3,5,9)*B2+C2' }
    case 'F35': return { D2: 'IF(C2=0,-1,(A2-B2)/C2)' }
    case 'F36': return { D2: 'B2-A2+IF(B2<A2,1440,0)-C2' }
    case 'F37': return { D2: 'A2*B2+C2' }
    case 'F38': return { D2: cents('(A2-B2)*C2') }
    case 'F39': return { D2: 'MIN(MAX(0,A2-B2),C2)' }
    // Neither F40 input accumulates fractional cents at an intermediate step.
    case 'F40': return { D2: 'ROUND(A2*((1+B2)^C2-1),2)' }
    case 'F41': return { D2: 'ROUND(MAX(A2-C2,0)*B2,4)' }
    case 'F42': return { D2: 'ROUND(A2-SUM(B2:C2),4)' }
    case 'F43': return { D2: '12*(C2-A2)+1-B2' }
    case 'F44': return { D2: '10*(A2-IF(B2<C2,1,0))+INT(MOD(B2-C2,12)/3)+1' }
    case 'F45': return { D2: 'IF(DATE(A2,B2,C2)>DATE(2024,3,1),0,IF(DATE(A2,B2,C2)>=DATE(2024,3,1)-30,1,2))' }
    case 'F46': return { D2: 'MAX(0,B2-A2,C2-B2)' }
    case 'F47': return { D2: 'COUNTIF(A2:B2,">"&C2)' }
    case 'F48': return { D2: 'MAX(A2:C2)-MIN(A2:C2)' }
    case 'F49': return { D2: 'IF(A2<0,-A2,IF(SUM(A2:B2)<0,-SUM(A2:B2),MAX(0,-SUM(A2:C2))))' }
    case 'F50': return { D2: 'ROUND((3*A2+B2)/4+C2,4)' }
  }
  throw Error('No worksheet control for ' + c.workflow)
}

type Control = { ref: string; formula: string; id: string; sheet: string; address: string; literal?: never }
type Probe = Control | { ref: string; literal: Value; formula?: never } | { ref: 'Z1'; formula: string; literal?: never }
export function businessControls(expanded = false) {
  return businessGrid(expanded).filter((p): p is Control => 'id' in p)
}
export function businessGrid(expanded = false) {
  const grid: Probe[] = [{ ref: 'Z1', formula: '37+5' }]
  const cases = expanded ? [...VBA_CASES, ...BUSINESS_CASES] : VBA_CASES
  for (const [i, c] of cases.entries()) {
    const base = 8 * i
    const ref = (a: string) => a[0] + (base + Number(a.slice(1)))
    const f = formulas(c)
    const input: Record<string, Value> = { ...c.input, T1: c.id }
    if (c.workflow === 'B2') input.P2 = input.C2
    if (c.lines) Object.assign(input, { N2: c.lines.input.B2, N3: c.lines.input.B3 })
    for (const address of Object.keys(c.changes)) if (!f[address]) throw Error('missing control ' + c.id + address)
    if (c.lines) for (const a of c.lines.outputs)
      if (!/^A[23]$/.test(a) || !f['M' + a[1]]) throw Error('missing line control ' + c.id + a)
    for (const [a, literal] of Object.entries(input)) {
      if (!/^[A-T][1-6]$/.test(a) || typeof literal === 'string' && !/^[ a-zA-Z0-9.@/+-]+$/.test(literal))
        throw Error('unexpected literal ' + c.id + ' ' + a)
      if (!f[a]) grid.push({ ref: ref(a), literal })
    }
    for (const [a, expression] of Object.entries(f)) {
      const formula = expression.replace(/\b([A-P])([1-6])\b/g, (_, col, row) => '$' + col + '$' + (base + Number(row)))
      const line = a.startsWith('M')
      grid.push({ id: c.id, ref: ref(a), formula, sheet: line ? 'Order Lines' : 'Data', address: line ? 'A' + a.slice(1) : a })
    }
  }
  return grid
}

export const businessBook = (expanded = false) => controlBook(businessGrid(expanded))
export const readBusinessBook = (bytes: Uint8Array, saved: boolean, expanded = false) => readControlBook(businessGrid(expanded), bytes, saved)

export async function captureBusiness(bytes: Uint8Array, excel: string, expanded = false) {
  if (!excel.trim()) throw Error('missing version')
  return { source: 'Excel worksheet controls', excel, manifestSha256: (expanded ? expandedSuite : suite).manifestSha256, inputSha256: digest(await businessBook(expanded)),
    savedSha256: digest(bytes), values: await readBusinessBook(bytes, true, expanded) }
}
