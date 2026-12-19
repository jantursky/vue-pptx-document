import { defineComponent, h } from 'vue'
import { Presentation, Slide, Text } from 'vue-pptx-document'

export const Deck = defineComponent(
  () => () =>
    h(Presentation, { title: 'Fixture' }, () =>
      h(Slide, null, () => h(Text, { x: 1, y: 1, w: 6, h: 1 }, () => 'Server text')),
    ),
)
