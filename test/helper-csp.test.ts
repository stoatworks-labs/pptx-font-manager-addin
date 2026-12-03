import { describe, it, expect } from 'vitest'
import { readFileSync } from 'node:fs'
import { resolve } from 'node:path'
import { HELPER_PORT } from '@fm/platform/helper'

/**
 * The pane asks the desktop app what is installed by loading an image from
 * loopback. The hosted CSP has to let that one image through — and a CSP that
 * is too narrow fails only in production, where _headers applies, and fails
 * silently: the pane just falls back to the probe that cannot see the fonts.
 */
describe('hosted CSP', () => {
  const headers = readFileSync(resolve(import.meta.dirname, '../public/_headers'), 'utf8')
  const csp = headers.split('\n').find((l) => l.trim().startsWith('Content-Security-Policy:')) ?? ''
  const imgSrc = csp.split(';').find((d) => d.trim().startsWith('img-src')) ?? ''

  it('lets the pane load the desktop app\'s reply', () => {
    expect(imgSrc.split(/\s+/)).toContain(`http://127.0.0.1:${HELPER_PORT}`)
  })

  it('does not open img-src any wider than that', () => {
    expect(imgSrc.trim().split(/\s+/).slice(1).sort()).toEqual(
      ["'self'", 'blob:', 'data:', `http://127.0.0.1:${HELPER_PORT}`].sort(),
    )
  })
})
