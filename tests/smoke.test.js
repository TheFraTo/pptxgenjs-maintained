'use strict'

const test = require('node:test')
const assert = require('node:assert/strict')
const { PNG, findAll, makeDeck } = require('./helpers/deck.js')

test('a presentation using each kind of object is a sound package', async () => {
	const deck = await makeDeck(pptx => {
		pptx.title = 'Smoke test'
		pptx.defineSlideMaster({ title: 'MASTER', background: { color: 'F1F1F1' }, objects: [{ text: { text: 'Footer', options: { x: 1, y: 5, w: 3, h: 0.3 } } }], slideNumber: { x: 9, y: 5 } })
		const slide = pptx.addSlide({ masterName: 'MASTER' })
		slide.addText('Hello', { x: 0.5, y: 0.5, w: 4, h: 0.5 })
		slide.addShape(pptx.ShapeType.rect, { x: 5, y: 0.5, w: 1, h: 1, fill: { color: 'FF0000' } })
		slide.addImage({ data: PNG, x: 7, y: 0.5, w: 1, h: 1 })
		slide.addTable([[{ text: 'A' }, { text: 'B' }]], { x: 0.5, y: 2, w: 4 })
		slide.addNotes('Some notes')
		pptx.addSlide().addChart(pptx.ChartType.bar, [{ name: 'Series', labels: ['a', 'b'], values: [1, 2] }], { x: 1, y: 1, w: 5, h: 3 })
	})

	assert.equal(findAll(deck.xml['ppt/presentation.xml'], 'p:sldId').length, 2)
	assert.equal(findAll(deck.xml['ppt/slides/slide1.xml'], 'a:tbl').length, 1)
	assert.equal(Object.keys(deck.workbooks).length, 1)
})
