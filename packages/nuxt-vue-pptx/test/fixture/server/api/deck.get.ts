import { renderToBuffer } from 'vue-pptx-document'
import { Deck } from '../../app/components/Deck'

// A server route that writes the deck: the server-side generation the module's recipe describes.
export default defineEventHandler(async (event) => {
  const bytes = await renderToBuffer(Deck)
  setResponseHeader(event, 'content-type', 'application/vnd.openxmlformats-officedocument.presentationml.presentation')
  return bytes
})
