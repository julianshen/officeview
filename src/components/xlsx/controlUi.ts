import { useEffect, useRef, useState } from 'react'
import type { CacheIdentity } from '../../xlsx/view/contracts'
import { sameControlOwner, type ControlResult, type ControlsClient, type ControlSnapshot } from './controlsClient'
import { errorNotice, failureNotice, plain, type Announce, type SheetNotice } from './sheetWords'

export interface ControlProps {
  owner: CacheIdentity
  client: ControlsClient
  open?: boolean
  invoker?: HTMLElement | null
  embedded?: boolean
  fallbackFocus?: () => void
  onClose: () => void
  onNotice: Announce
  onApplied: (snapshot: ControlSnapshot) => void
}
export function useControlLifetime(props: ControlProps) {
  const latest = useRef(props); latest.current = props
  const ownerKey = JSON.stringify(props.owner), previous = useRef(ownerKey), active = useRef(false), sequence = useRef(0)
  const controller = useRef<AbortController | null>(null), dispose = useRef<() => void>(() => {})
  const [invalid, setInvalid] = useState(false)
  useEffect(() => {
    if (previous.current !== ownerKey && props.open !== false && active.current) {
      active.current = false; controller.current?.abort(); dispose.current(); setInvalid(true)
      latest.current.onNotice(plain('sheet.stale')); latest.current.onClose()
    } else { active.current = props.open !== false; setInvalid(false) }
    previous.current = ownerKey
    return () => { controller.current?.abort(); dispose.current() }
  }, [ownerKey, props.open])
  useEffect(() => () => { active.current = false; controller.current?.abort(); dispose.current() }, [])
  const begin = () => {
    controller.current?.abort()
    const abort = new AbortController(), id = ++sequence.current, owner = { ...latest.current.owner }
    controller.current = abort
    const current = () => active.current && id === sequence.current && !abort.signal.aborted && sameControlOwner(owner, latest.current.owner) && sameControlOwner(owner, latest.current.client.owner())
    const accepts = (result: ControlResult) => current() || (active.current && id === sequence.current && !abort.signal.aborted && 'snapshot' in result
      && sameControlOwner(result.snapshot.owner, latest.current.client.owner()) && (sameControlOwner(latest.current.owner, owner) || sameControlOwner(latest.current.owner, result.snapshot.owner)))
    return { signal: abort.signal, owner, current, accepts }
  }
  const cancel = (restore = true) => {
    active.current = false; sequence.current++; controller.current?.abort(); dispose.current()
    const p = latest.current
    p.onClose()
    if (restore && !p.embedded) {
      if (p.invoker?.isConnected && sameControlOwner(p.owner, p.client.owner())) p.invoker.focus()
      else p.fallbackFocus?.()
    }
  }
  const error = (message: unknown) => errorNotice(message, 'sheet.unavailable')
  const result = (outcome: ControlResult, notice: SheetNotice) => {
    if (!('snapshot' in outcome)) { latest.current.onNotice(failureNotice(outcome)); return false }
    active.current = false; dispose.current()
    const p = latest.current
    p.onApplied(outcome.snapshot)
    if (sameControlOwner(outcome.snapshot.owner, p.client.owner())) p.onNotice(notice)
    p.onClose()
    if (!p.embedded) {
      if (p.invoker?.isConnected && p.owner.docId === outcome.snapshot.owner.docId && p.owner.sheetId === outcome.snapshot.owner.sheetId) p.invoker.focus()
      else p.fallbackFocus?.()
    }
    return true
  }
  return { begin, cancel, result, error, invalid, dispose, ownerKey }
}
