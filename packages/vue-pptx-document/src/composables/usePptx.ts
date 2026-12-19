import {
  getCurrentInstance,
  onMounted,
  onScopeDispose,
  ref,
  shallowReadonly,
  shallowRef,
  type Component,
  type MaybeRefOrGetter,
  type Ref,
} from 'vue'

import { collect, type PptxWarning } from '../core/diagnostics'
import { pptx, type PptxInstance } from '../core/pptx'
import type { ReactivePropsArgs } from '../core/props'
import type { WriteOptions } from '../core/write'

type Props = Record<string, unknown>

/** How long a replaced object URL stays valid, so a download that's still reading it can finish. */
const REVOKE_DELAY = 10_000

export interface UsePptxOptions extends WriteOptions {
  /** Milliseconds to wait after a change before rendering again. */
  debounce?: number
  /** Render on mount and after every change. Off: render only when you call `update()`. */
  auto?: boolean
}

export interface UsePptxReturn {
  blob: Readonly<Ref<Blob | null>>
  url: Readonly<Ref<string | null>>
  loading: Readonly<Ref<boolean>>
  /** How much of the current render is done, from 0 to 1. */
  progress: Readonly<Ref<number>>
  error: Readonly<Ref<unknown>>
  /** The warnings of the latest finished render. */
  warnings: Readonly<Ref<readonly PptxWarning[]>>
  /** Renders now and resolves with the new Blob. */
  update: () => Promise<Blob | null>
}

/**
 * Renders `presentation` to a .pptx Blob and an object URL, and renders again after reactive
 * changes. Rendering starts on mount, so server-side rendering never runs PptxGenJS.
 */
export function usePptx<C extends Component>(
  presentation: C,
  ...[documentProps, options = {}]: ReactivePropsArgs<C, [options?: UsePptxOptions]>
): UsePptxReturn {
  const props = documentProps as MaybeRefOrGetter<Props | undefined>
  const { debounce = 300, auto = true, ...write } = options
  const blob = shallowRef<Blob | null>(null)
  const url = ref<string | null>(null)
  const loading = ref(auto)
  const progress = ref(0)
  const error = shallowRef<unknown>(null)
  const warnings = shallowRef<readonly PptxWarning[]>([])
  let instance: PptxInstance | undefined
  let stop: (() => void) | undefined
  let disposed = false
  let run = 0
  // The render in flight. A newer render or unmounting cancels it.
  let controller: AbortController | undefined
  let timer: ReturnType<typeof setTimeout> | undefined
  const retiring = new Map<string, ReturnType<typeof setTimeout>>()

  const retire = (old: string): void => {
    retiring.set(
      old,
      setTimeout(() => {
        retiring.delete(old)
        URL.revokeObjectURL(old)
      }, REVOKE_DELAY),
    )
  }

  const setUrl = (next: string | null): void => {
    if (url.value) retire(url.value)
    url.value = next
  }

  const start = (): void => {
    if (disposed || instance) return
    instance = pptx<Component>(presentation, props)
    if (auto) {
      stop = instance.onChange(() => {
        clearTimeout(timer)
        timer = setTimeout(() => void update(), debounce)
      })
    }
  }

  const update = async (): Promise<Blob | null> => {
    start()
    if (!instance) return null
    clearTimeout(timer)
    const current = ++run
    controller?.abort()
    const attempt = new AbortController()
    controller = attempt
    loading.value = true
    progress.value = 0
    const collected = collect(write)
    const signals = [write.signal, attempt.signal].filter((item): item is AbortSignal => item !== undefined)
    try {
      const result = await instance.toBlob({
        ...write,
        ...collected.options,
        signal: AbortSignal.any(signals),
        onProgress: (step) => {
          write.onProgress?.(step)
          if (current === run) progress.value = step.total === 0 ? 1 : step.done / step.total
        },
      })
      if (current !== run) return result
      blob.value = result
      setUrl(URL.createObjectURL(result))
      error.value = null
      return result
    } catch (caught) {
      if (current === run) error.value = caught
      return null
    } finally {
      if (current === run) {
        loading.value = false
        controller = undefined
        warnings.value = collected.warnings
      }
    }
  }

  const begin = (): void => {
    start()
    if (auto) void update()
  }

  if (getCurrentInstance()) onMounted(begin)
  else begin()

  onScopeDispose(() => {
    disposed = true
    run++
    controller?.abort()
    clearTimeout(timer)
    stop?.()
    instance?.unmount()
    for (const [old, pending] of retiring) {
      clearTimeout(pending)
      URL.revokeObjectURL(old)
    }
    retiring.clear()
    if (url.value) URL.revokeObjectURL(url.value)
    url.value = null
  })

  return {
    blob: shallowReadonly(blob),
    url: shallowReadonly(url),
    loading: shallowReadonly(loading),
    progress: shallowReadonly(progress),
    error: shallowReadonly(error),
    warnings: shallowReadonly(warnings),
    update,
  }
}
