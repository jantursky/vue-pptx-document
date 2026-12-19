// node --test scripts/trim-define-component.test.js
import assert from 'node:assert/strict'
import { describe, it } from 'node:test'

import { trimDefineComponent } from './trim-define-component.js'

const args = Array.from({ length: 19 }, (_, i) => `A${i}`).join(', ')
const twenty = (last) => `declare const X: DefineComponent<${args}, ${last}>`

describe('trimDefineComponent', () => {
  it('drops a trailing any from a 20-argument DefineComponent', () => {
    assert.equal(trimDefineComponent(twenty('any')), `declare const X: DefineComponent<${args}>`)
  })

  it('keeps a trailing argument that is not any', () => {
    assert.equal(trimDefineComponent(twenty('HTMLDivElement')), twenty('HTMLDivElement'))
  })

  it('keeps lists of other lengths, and nested generics', () => {
    const nineteen = 'DefineComponent<A, B, C, D, E, F, G, H, I, J, K, L, M, N, O, P, Q, R, S>'
    assert.equal(trimDefineComponent(nineteen), nineteen)
    const nested = 'DefineComponent<Readonly<Map<string, any>>, {}>'
    assert.equal(trimDefineComponent(nested), nested)
  })
})
