'use strict'

const test = require('node:test')
const assert = require('node:assert/strict')
const { PNG, PptxGenJS, openDeck } = require('./helpers/deck.js')

const pos = { x: 1, y: 1, w: 4, h: 2 }
const SERIES = [{ name: 'S', labels: ['a', 'b'], values: [1, 2] }]

function deepFreeze (value) {
	if (value && typeof value === 'object') {
		Object.values(value).forEach(deepFreeze)
		Object.freeze(value)
	}
	return value
}

/** Uses each kind of object, with every option that the library is known to rewrite. */
function fill (pptx, wrap = value => value) {
	const shadow = { type: 'outer', color: 'FF0000', blur: 3, offset: 2, angle: 45, opacity: 0.5 }
	pptx.defineSlideMaster(wrap({
		title: 'M',
		background: { color: 'FFFFFF' },
		objects: [
			{ placeholder: { options: { name: 'body', type: 'body', ...pos }, text: 'Click' } },
			{ text: { text: 'fixed', options: { ...pos, shadow } } },
			{ image: { ...pos, data: PNG } },
			{ rect: { ...pos, shadow } },
			{ line: { ...pos, line: { color: 'FF0000' } } },
		],
		slideNumber: { x: 1, y: 5 },
	}))
	const slide = pptx.addSlide(wrap({ masterName: 'M' }))
	slide.background = wrap({ data: PNG })
	slide.addText(wrap([{ text: 'a\nb', options: { bullet: true, hyperlink: { url: 'https://example.com' } } }, { text: 'c', options: { fontSize: 30 } }]), wrap({ ...pos, shadow, margin: [1, 2, 3, 4], glow: { size: 4 } }))
	slide.addText('text', wrap({ ...pos, fontSize: 20, line: { color: 'FF0000' } }))
	slide.addShape('rect', wrap({ ...pos, shadow, fill: { color: 'FF0000' }, line: { color: 'FF0000' } }))
	slide.addImage(wrap({ ...pos, data: PNG, shadow, hyperlink: { slide: 1 } }))
	slide.addTable(wrap([[{ text: 'A', options: { colspan: 2, rowspan: 2, hyperlink: { url: 'https://example.com' } } }, 'B'], ['C'], ['D', 'E', 'F']]), wrap({ ...pos, border: { pt: 1 }, margin: 5 }))
	slide.addTable(wrap(Array.from({ length: 40 }, () => ['a', 'b'])), wrap({ ...pos, autoPage: true, autoPageRepeatHeader: true, colW: [1, 2] }))
	slide.addChart('bar', wrap(SERIES), wrap({ ...pos, shadow, valGridLine: { size: -1, style: 'x' }, plotArea: { border: {} }, layout: { x: 2 } }))
	slide.addChart(wrap([{ type: 'bar', data: SERIES, options: {} }, { type: 'line', data: SERIES, options: {} }]), wrap({ ...pos }))
	slide.addMedia(wrap({ ...pos, type: 'video', data: 'video/mp4;base64,AAAA', extn: 'mp4', cover: PNG }))
	slide.addNotes('notes')
}

test('options are never modified (frozen objects work)', async () => {
	const pptx = new PptxGenJS()
	fill(pptx, deepFreeze)
	await openDeck(await pptx.write({ outputType: 'nodebuffer' }))
})

test('writing twice gives the same presentation', async () => {
	const pptx = new PptxGenJS()
	fill(pptx)
	const [first, second] = [await pptx.write({ outputType: 'nodebuffer' }), await pptx.write({ outputType: 'nodebuffer' })]
	const [one, two] = [await openDeck(first), await openDeck(second)]
	assert.deepEqual(Object.keys(two.parts), Object.keys(one.parts))
	for (const name of Object.keys(one.xml)) {
		if (name !== 'docProps/core.xml') assert.equal(two.text(name), one.text(name), name)
	}
})
