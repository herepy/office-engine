import { useEffect, useRef, useState } from 'react'
import type { DocSource } from '../core/source'
import { DocumentClient, type OpenOptions } from '../core/worker/client'
import type { Events } from '../core/worker/protocol'

export interface DocumentState {
  client: DocumentClient | null
  error: Error | null
  loading: boolean
  progress: Events['progress'] | null
}

/**
 * Opens a document in a worker and closes it on unmount / source change.
 * `keep`: on a source change, the document shown stays (and usable) until the next one is open — the live preview
 * of an edited source.
 * `retainPrevious`: keep the client before the new one alive after the handoff, for a viewer that shows it while
 * the new view is laid out. The caller closes it; the clients are also closed on unmount.
 */
export function useDocument(src: DocSource | null | undefined, options: OpenOptions = {}, keep = false, retainPrevious = false): DocumentState {
  const [state, setState] = useState<DocumentState>({ client: null, error: null, loading: !!src, progress: null })
  const { name, worker, credentials, language } = options
  const headersKey = options.headers ? JSON.stringify(options.headers) : ''
  const shown = useRef<DocumentClient | null>(null)
  /** clients handed off to a viewer that has not closed them yet */
  const retained = useRef(new Set<DocumentClient>())
  const keepRef = useRef(keep)
  keepRef.current = keep
  const retainRef = useRef(retainPrevious)
  retainRef.current = retainPrevious
  /** the client shown from now on; the one before it is closed, or retained for a staged view */
  const show = (c: DocumentClient | null, retainOld = false) => {
    const old = shown.current
    if (old && old !== c) {
      if (retainOld) retained.current.add(old)
      else old.destroy()
    }
    shown.current = c
  }
  const dropRetained = () => {
    for (const c of retained.current) c.destroy()
    retained.current.clear()
  }
  useEffect(() => () => {
    show(null)
    dropRetained()
  }, [])
  useEffect(() => {
    if (!src) {
      show(null)
      dropRetained()
      setState({ client: null, error: null, loading: false, progress: null })
      return
    }
    let live = true
    if (keepRef.current && shown.current) setState((s) => ({ ...s, error: null, loading: true }))
    else {
      show(null)
      dropRetained()
      setState({ client: null, error: null, loading: true, progress: null })
    }
    // a load given up (another source, the viewer gone) ends its worker: a large file is not downloaded and read to the end for nothing
    const giveUp = new AbortController()
    DocumentClient.open(src, {
      name,
      worker,
      credentials,
      language,
      headers: headersKey ? JSON.parse(headersKey) : undefined,
      onProgress: (p) => live && setState((s) => ({ ...s, progress: p })),
      signal: giveUp.signal,
    }).then(
      (c) => {
        if (!live) return c.destroy()
        show(c, keepRef.current && retainRef.current)
        c.on('progress', (p) => live && shown.current === c && setState((s) => ({ ...s, progress: p })))
        setState((s) => ({ ...s, client: c, loading: false }))
      },
      (e: Error) => {
        if (!live) return
        // a source change that fails leaves the document shown as it is; its error is reported, not drawn over it
        if (keepRef.current && shown.current) {
          setState((s) => ({ ...s, error: e, loading: false, progress: null }))
          return
        }
        show(null)
        dropRetained()
        setState({ client: null, error: e, loading: false, progress: null })
      },
    )
    return () => {
      live = false
      giveUp.abort()
    }
  }, [src, name, worker, credentials, headersKey, language])
  return state
}
