/**
 * A scripted stand-in for a language model, for the `?controller` panel's Assistant mode. It understands a few typed
 * commands, calls the assistant's tools for them and streams a short reply a few words at a time. It makes no network
 * request. Anything it does not understand gets the help text.
 */
import type { Agent, AgentTurn } from '../../packages/assistant/src/ui/index'

export const FAKE_AGENT_HELP = 'I am a scripted demo agent. Try: "outline", "find <word>", "read page 2", "go to page 3", "go to slide 2", "present", "next slide" or "stop show".'

const CHUNK_MS = 35
const QUOTE_CHARS = 160

type Result = Record<string, unknown>

const pause = (ms: number, signal: AbortSignal) => new Promise<void>((resolve) => {
  if (signal.aborted) return resolve()
  const onAbort = () => {
    clearTimeout(timer)
    resolve()
  }
  const timer = setTimeout(() => {
    signal.removeEventListener('abort', onAbort)
    resolve()
  }, ms)
  signal.addEventListener('abort', onAbort, { once: true })
})

const failed = (result: Result): string | undefined => (typeof result.error === 'string' ? result.error : undefined)

const plural = (n: number, one: string) => `${n} ${one}${n === 1 ? '' : /(s|x|z|ch|sh)$/.test(one) ? 'es' : 's'}`

const UNIT: Record<string, string> = { document: 'page', slides: 'slide', sheets: 'sheet' }

async function outline(tools: AgentTurn['tools']): Promise<string> {
  const result = (await tools.run('get_outline', {})) as Result
  const error = failed(result)
  if (error) return `I couldn't read the outline (${error}).`
  const kind = String(result.kind)
  const count = typeof result.count === 'number' ? result.count : 0
  const intro = `This ${kind === 'slides' ? 'deck' : kind === 'sheets' ? 'workbook' : 'document'} has ${plural(count, UNIT[kind] ?? 'page')}.`
  if (result.copy_allowed === false) return `${intro} Copying is turned off, so I won't list what is in it.`
  const items = [
    ...((result.headings as Array<{ text: string }> | undefined) ?? []).map((h) => h.text),
    ...((result.titles as Array<{ slide: number; text: string }> | undefined) ?? []).map((t) => `slide ${t.slide}: ${t.text}`),
    ...((result.sheets as string[] | undefined) ?? []),
  ].slice(0, 5)
  return items.length === 0 ? `${intro} I found no headings.` : `${intro} It starts with: ${items.join('; ')}.`
}

async function find(tools: AgentTurn['tools'], word: string): Promise<string> {
  const result = (await tools.run('search', { query: word })) as Result
  const error = failed(result)
  if (error) return `The search didn't work (${error}).`
  const total = typeof result.total === 'number' ? result.total : 0
  if (total === 0) return `I found no matches for "${word}".`
  return `I found ${plural(total, 'match')} for "${word}" and the viewer is showing the first one.`
}

async function read(tools: AgentTurn['tools'], unit: 'page' | 'slide', n: number): Promise<string> {
  const result = (await tools.run('get_text', { [unit]: n })) as Result
  const error = failed(result)
  if (error) return `I couldn't read ${unit} ${n} (${error}).`
  const text = String(result.text ?? '').replace(/\s+/g, ' ').trim()
  if (text === '') return `${unit[0].toUpperCase()}${unit.slice(1)} ${n} has no text.`
  const quote = text.length > QUOTE_CHARS ? `${text.slice(0, QUOTE_CHARS)}…` : text
  return `${unit[0].toUpperCase()}${unit.slice(1)} ${n} reads: "${quote}"`
}

async function goTo(tools: AgentTurn['tools'], unit: 'page' | 'slide' | 'sheet_number', n: number): Promise<string> {
  const result = (await tools.run('go_to', { [unit]: n })) as Result
  const error = failed(result)
  const label = unit === 'sheet_number' ? 'sheet' : unit
  if (error) return `I couldn't go to ${label} ${n} (${error}).`
  return `Here is ${label} ${n}.`
}

async function slideshow(tools: AgentTurn['tools'], action: 'start' | 'next' | 'exit'): Promise<string> {
  const result = (await tools.run('slideshow', { action })) as Result
  const error = failed(result)
  if (action === 'start') {
    if (error === 'needs-user') return 'Okay, no slideshow for now.'
    if (error) return `I couldn't start the slideshow (${error}).`
    return result.already ? `The slideshow is already running, on slide ${String(result.slide)}.` : `The slideshow is running from slide ${String(result.slide)}.`
  }
  if (error === 'not-presenting') return 'No slideshow is running. Say "present" to start one.'
  if (error) return `That didn't work (${error}).`
  if (result.presenting === false) return 'The slideshow has ended.'
  return `Now on slide ${String(result.slide)}.`
}

/** Runs the command and returns the reply, or the help text when the command is not one of the scripted ones. */
async function answer(message: string, tools: AgentTurn['tools']): Promise<string> {
  const text = message.trim().toLowerCase()
  let m: RegExpMatchArray | null
  if (text === 'outline') return outline(tools)
  if ((m = /^find\s+(.+)$/i.exec(message.trim()))) return find(tools, m[1].trim())
  if ((m = /^read\s+(page|slide)\s+(\d+)$/.exec(text))) return read(tools, m[1] as 'page' | 'slide', Number(m[2]))
  if ((m = /^go\s+to\s+(page|slide|sheet)\s+(\d+)$/.exec(text))) return goTo(tools, m[1] === 'sheet' ? 'sheet_number' : (m[1] as 'page' | 'slide'), Number(m[2]))
  if (text === 'present') return slideshow(tools, 'start')
  if (text === 'next slide') return slideshow(tools, 'next')
  if (text === 'stop show') return slideshow(tools, 'exit')
  return FAKE_AGENT_HELP
}

/** The demo's agent: a short wait, the tool calls, then the reply, streamed a word at a time. */
export const fakeAgent: Agent = async function* ({ message, tools, signal }) {
  await pause(CHUNK_MS * 4, signal)
  const reply = await answer(message, tools)
  for (const chunk of reply.match(/\S+\s*/g) ?? []) {
    if (signal.aborted) return
    yield chunk
    await pause(CHUNK_MS, signal)
  }
}
