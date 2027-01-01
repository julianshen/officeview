import { check } from './compound'

// Mac OS Chinese Traditional, code page 10002: Big5 as first published, with no
// later extension, and five single bytes of Apple's own. No browser decodes it by
// name. The Hanzi blocks are the part every Big5 decoder agrees on, so those go
// to the platform; the symbol rows, where decoders differ, are spelled out here
// as macOS decodes them (validation/vba-native/2027-01-01/V61.md).
// Rows A1 to A3: trail bytes 40-7E then A1-FE, 157 to a row, ending at A3BF.
const SYMBOLS = '　，、。．·；：？！︰⋯‥，、．．；：？！｜–︱—︳＿︴﹏（）︵︶｛｝︷︸〔〕︹︺【】︻︼《》︽︾〈〉︿﹀「」﹁﹂『』﹃﹄（）｛｝〔〕‘’“”〝〞‵′＃＆＊※§〃○●△▲◎☆★◇◆□■▽▼㊣℅‾‾＿＿﹉﹊﹍﹎﹋﹋﹟﹠﹡＋－×÷±√＜＞＝≦≧≠∞≒≡﹢﹣﹤﹥﹦∼∩∪⊥∠∟⊿㏒㏑∫∮∵∴♀♂⊕☉↑↓←→↖↗↙↘∥∣／＼／＼＄¥〒¢£％＠℃℉﹩﹪﹫㏕㎜㎝㎞㏎㎡㎎㎏㏄°兙兛兞兝兡兣嗧瓩糎▁▂▃▄▅▆▇█▏▎▍▌▋▊▉┼┴┬┤├▔─││┌┐└┘╭╮╰╯═╞╪╡◢◣◥◤╱╲╳０１２３４５６７８９ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ〡〢〣〤〥〦〧〨〩十卄卅ＡＢＣＤＥＦＧＨＩＪＫＬＭＮＯＰＱＲＳＴＵＶＷＸＹＺａｂｃｄｅｆｇｈｉｊｋｌｍｎｏｐｑｒｓｔｕｖｗｘｙｚΑΒΓΔΕΖΗΘΙΚΛΜΝΞΟΠΡΣΤΥΦΧΨΩαβγδεζηθικλμνξοπρστυφχψωㄅㄆㄇㄈㄉㄊㄋㄌㄍㄎㄏㄐㄑㄒㄓㄔㄕㄖㄗㄘㄙㄚㄛㄜㄝㄞㄟㄠㄡㄢㄣㄤㄥㄦㄧㄨㄩ˙ˉˊˇˋ'
const SINGLE: Record<number, string> = { 0x80: '\\', 0xa0: '\u00a0', 0xfd: '\u00a9', 0xfe: '\u2122', 0xff: '\u2026' }

export function macChineseTraditional() {
  const big5 = new TextDecoder('big5', { fatal: true })
  return {
    decode(bytes: Uint8Array) {
      let text = '', run = 0, i = 0
      // ASCII and Hanzi pairs wait in bytes[run, i) and are decoded together.
      const flush = (next: string) => {
        if (i > run) text += big5.decode(bytes.subarray(run, i))
        text += next
      }
      while (i < bytes.length) {
        const lead = bytes[i]
        if (lead < 0x80) { i++; continue }
        if (SINGLE[lead] !== undefined) { flush(SINGLE[lead]); run = ++i; continue }
        const trail = bytes[i + 1]
        check(lead >= 0xa1 && lead <= 0xf9 && ((trail >= 0x40 && trail <= 0x7e) || (trail >= 0xa1 && trail <= 0xfe)))
        if (lead <= 0xa3) {
          const symbol = SYMBOLS[(lead - 0xa1) * 157 + trail - (trail < 0x80 ? 0x40 : 0x62)]
          check(symbol)
          flush(symbol)
          run = i += 2
          continue
        }
        const pair = lead << 8 | trail
        check((pair >= 0xa440 && pair <= 0xc67e) || (pair >= 0xc940 && pair <= 0xf9d5))
        i += 2
      }
      flush('')
      return text
    },
  }
}
