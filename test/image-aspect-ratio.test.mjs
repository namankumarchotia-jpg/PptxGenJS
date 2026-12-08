// Regression test for https://github.com/gitbrent/PptxGenJS/issues/1286
// `getSmartParseNumber()` guesses inches vs EMU per dimension (a number < 100
// is inches, >= 100 is already-EMU), so a pixel-sized image like w: 2899,
// h: 97 got mixed units ({ w: 2899, h: 88696800 }) and a garbage aspect ratio
// (`<a:srcRect l="-32635313919" .../>`, which PowerPoint reports as damaged).
// `cover`/`contain` only use the w/h ratio, so they now use the raw w/h
// (one consistent unit for both dims); `crop` still uses the EMU values.
// Run with: `npm run build && npm test`
// Plain Node assertions, no framework. Expected values were computed
// independently from the issue text and the sizing formulas (see the draft
// note), not copied from library output.
import PptxGenJS from '../src/bld/pptxgen.cjs.js'
import { execFileSync } from 'node:child_process'
import { mkdtempSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import assert from 'node:assert/strict'

// Minimal valid 1x1 PNG (the image content is irrelevant here; w/h come from options)
const PNG_1X1 = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==', 'base64')
const dir = mkdtempSync(join(tmpdir(), 'pptx-1286-'))
const imgPath = join(dir, 'test-img-1286.png')
writeFileSync(imgPath, PNG_1X1)

async function srcRectFor (imageOpts) {
	const pres = new PptxGenJS()
	const slide = pres.addSlide()
	slide.addImage({ x: '19%', y: '54%', path: imgPath, ...imageOpts })
	const out = join(dir, 'Test.pptx')
	await pres.writeFile({ fileName: out })
	const slideXml = execFileSync('unzip', ['-p', out, 'ppt/slides/slide1.xml'], { encoding: 'utf8' })
	const m = slideXml.match(/<a:srcRect[^/]*\/>/)
	assert.ok(m, 'expected an <a:srcRect> element in slide1.xml')
	return m[0]
}

let checks = 0

// 1. The reporter's case: w: 2899, h: 97 (pixels), sizing contain 36% x 3%.
//    Expected value from the issue, verified by independent computation.
assert.equal(
	await srcRectFor({ w: 2899, h: 97, sizing: { type: 'contain', w: '36%', h: '3%' } }),
	'<a:srcRect l="0" r="0" t="-20047" b="-20047"/>',
	'reporter case (contain, 2899x97)',
)
checks++

// 2. Same image with `cover` instead of `contain`.
assert.equal(
	await srcRectFor({ w: 2899, h: 97, sizing: { type: 'cover', w: '36%', h: '3%' } }),
	'<a:srcRect l="14310" r="14310" t="0" b="0"/>',
	'cover, 2899x97',
)
checks++

// 3. Reversed dims (tall image): w: 97, h: 2899, contain. The old code mixed
//    the units the other way round and produced a different (wrong) value.
assert.equal(
	await srcRectFor({ w: 97, h: 2899, sizing: { type: 'contain', w: '36%', h: '3%' } }),
	'<a:srcRect l="-31829038" r="-31829038" t="0" b="0"/>',
	'contain, tall image 97x2899',
)
checks++

// 4. Numeric strings hit the same per-dimension heuristic, so they get the fix too.
assert.equal(
	await srcRectFor({ w: '2899', h: '97', sizing: { type: 'contain', w: '36%', h: '3%' } }),
	'<a:srcRect l="0" r="0" t="-20047" b="-20047"/>',
	'contain, numeric-string dims',
)
checks++

// 5. Normal inches case must be unchanged: w: 5, h: 3 (both < 100, so both
//    were already converted consistently). Same value before and after the fix.
assert.equal(
	await srcRectFor({ w: 5, h: 3, sizing: { type: 'contain', w: '36%', h: '3%' } }),
	'<a:srcRect l="-590000" r="-590000" t="0" b="0"/>',
	'contain, inches 5x3 unchanged',
)
checks++

// 6. `crop` intentionally keeps the EMU-converted dims (it compares against the
//    EMU box dims), so its output is unchanged from unpatched master.
assert.equal(
	await srcRectFor({ w: 2899, h: 97, sizing: { type: 'crop', w: '36%', h: '3%' } }),
	'<a:srcRect l="0" r="-113450880" t="0" b="99826"/>',
	'crop output unchanged',
)
checks++

// 7. No garbage srcRect anywhere: the bug's signature value must not appear.
const reporterAgain = await srcRectFor({ w: 2899, h: 97, sizing: { type: 'contain', w: '36%', h: '3%' } })
assert.ok(!reporterAgain.includes('-32635313919'), 'no -32635313919 srcRect value')
checks++

console.log(`image-aspect-ratio: ${checks}/${checks} checks passed`)
