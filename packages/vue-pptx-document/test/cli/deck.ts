import { defineComponent, h } from 'vue'
import { Presentation, Slide, Text } from '../../src/index'

export default defineComponent(
  () => () =>
    h(Presentation, { title: 'CLI deck' }, () =>
      h(Slide, null, () => h(Text, { x: 1, y: 1, w: 6, h: 1 }, () => 'Rendered by the CLI')),
    ),
)
