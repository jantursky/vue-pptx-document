<script setup lang="ts">
import { computed, onScopeDispose, ref, shallowRef, useSlots, type Component } from 'vue'

import { downloadPptx } from '../core/pptx'
import { VISUALLY_HIDDEN as HIDDEN } from './visually-hidden'

// The attributes belong to the button, not to the wrapper around it and its announcements.
defineOptions({ inheritAttrs: false })

const props = withDefaults(
  defineProps<{
    /** The presentation component, rendered on each click. */
    document: Component
    documentProps?: Record<string, unknown>
    fileName?: string
    /** Announced to screen readers while the file is built. */
    preparingText?: string
    /** Announced when the file is saved. */
    doneText?: string
    /** Show the failure message on screen, next to the button. Hidden by default. */
    showError?: boolean
  }>(),
  {
    documentProps: undefined,
    fileName: 'presentation.pptx',
    preparingText: 'Preparing presentation…',
    doneText: 'Presentation downloaded',
    showError: false,
  },
)

const emit = defineEmits<{
  done: [blob: Blob]
  error: [error: unknown]
}>()

defineSlots<{
  default?: (props: { loading: boolean; error: unknown }) => unknown
  /** Replaces the failure message. Receives the thrown error and its message. */
  error?: (props: { error: unknown; message: string }) => unknown
}>()
const slots = useSlots()
// The message is visible when asked for, or when the app supplies its own error slot.
const errorVisible = computed(() => props.showError || slots.error !== undefined)

const errorMessage = (value: unknown): string => (value instanceof Error ? value.message : String(value))

const loading = ref(false)
const error = shallowRef<unknown>(null)
const status = ref('')

// The file is built on click, not on every change, so editing a large deck stays fast.
// Leaving the page cancels a build that is still running.
let controller: AbortController | undefined
onScopeDispose(() => controller?.abort())

const download = async (): Promise<void> => {
  if (loading.value) return
  loading.value = true
  error.value = null
  status.value = props.preparingText
  const attempt = new AbortController()
  controller = attempt
  try {
    emit('done', await downloadPptx(props.document, props.documentProps, props.fileName, { signal: attempt.signal }))
    status.value = props.doneText
  } catch (caught) {
    status.value = ''
    if (attempt.signal.aborted) return
    error.value = caught
    emit('error', caught)
  } finally {
    if (controller === attempt) controller = undefined
    loading.value = false
  }
}
</script>

<template>
  <button
    v-bind="$attrs"
    type="button"
    data-pptx-download
    :aria-busy="loading ? 'true' : undefined"
    :data-loading="loading ? '' : undefined"
    @click="download"
  >
    <slot :loading="loading" :error="error">{{ loading ? 'Preparing…' : 'Download PPTX' }}</slot>
  </button>
  <span data-pptx-download-status role="status" aria-live="polite" :style="HIDDEN">{{ status }}</span>
  <span v-if="error" data-pptx-download-error role="alert" :style="errorVisible ? undefined : HIDDEN">
    <slot name="error" :error="error" :message="errorMessage(error)">{{ errorMessage(error) }}</slot>
  </span>
</template>
