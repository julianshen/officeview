import { blobRangeSource, readPartBytes, readZipInventory } from '../zip-stream'
import { inventoryLimits } from '../../xlsx/storage/admission'
import { importLimitsFor } from '../../xlsx/storage/importSession'

// Only the inventory and this one part are read from the retained Blob.
export async function readPagedProject(blob: Blob, part: string, cap: number) {
  const src = blobRangeSource(blob)
  const entry = (await readZipInventory(src, inventoryLimits(importLimitsFor('D')))).find(part)
  if (!entry || entry.compressedSize > cap || entry.uncompressedSize > cap) throw new Error('Project unavailable')
  let remaining = cap
  return readPartBytes(src, entry, cap, {
    signal: new AbortController().signal,
    budget: { charge(n) { remaining -= n; if (remaining < 0) throw new Error('Project too large') } },
  })
}
