'use strict'

const test = require('node:test')
const assert = require('node:assert/strict')
const { PNG, find, findAll, makeSlide } = require('./helpers/deck.js')

const pos = { x: 1, y: 1, w: 2, h: 1 }

/** Adds the same shadow to a shape, a text and an image, and returns the three effects. */
async function shadows (shadow) {
	const deck = await makeSlide(slide => {
		slide.addShape('rect', { ...pos, shadow })
		slide.addText('text', { ...pos, shadow })
		slide.addImage({ ...pos, data: PNG, shadow })
	})
	const effects = findAll(deck.slide, 'a:effectLst').filter(node => node.children.length > 0).map(node => node.children[0])
	assert.equal(effects.length, 3)
	return effects
}

test('an outer shadow has the values of its options', async () => {
	for (const effect of await shadows({ type: 'outer', color: 'FF0000', blur: 3, offset: 2, angle: 45, opacity: 0.5 })) {
		assert.equal(effect.name, 'a:outerShdw')
		assert.deepEqual([effect.attrs.blurRad, effect.attrs.dist, effect.attrs.dir], ['38100', '25400', '2700000'])
		assert.equal(find(effect, 'a:srgbClr').attrs.val, 'FF0000')
		assert.equal(find(effect, 'a:alpha').attrs.val, '50000')
	}
})

test('an inner shadow only has the attributes it is allowed to have', async () => {
	for (const effect of await shadows({ type: 'inner', color: 'FF0000', blur: 3, offset: 2, angle: 45, opacity: 0.5 })) {
		assert.equal(effect.name, 'a:innerShdw')
		assert.deepEqual(Object.keys(effect.attrs).sort(), ['blurRad', 'dir', 'dist'])
	}
})

test('a zero in a shadow is a value, not a missing option', async () => {
	for (const effect of await shadows({ type: 'outer', color: 'FF0000', blur: 0, offset: 0, angle: 0, opacity: 0 })) {
		assert.deepEqual([effect.attrs.blurRad, effect.attrs.dist, effect.attrs.dir], ['0', '0', '0'])
		assert.equal(find(effect, 'a:alpha').attrs.val, '0')
	}
})

test('a negative shadow offset turns the shadow around', async () => {
	for (const effect of await shadows({ type: 'outer', color: 'FF0000', offset: -2, angle: 45 })) {
		assert.deepEqual([effect.attrs.dist, effect.attrs.dir], ['25400', '13500000'])
	}
})

test('shadow colors can have a hash or come from the theme', async () => {
	for (const effect of await shadows({ type: 'outer', color: '#ff0000' })) assert.equal(find(effect, 'a:srgbClr').attrs.val, 'FF0000')
	for (const effect of await shadows({ type: 'outer', color: 'accent1' })) assert.equal(find(effect, 'a:schemeClr').attrs.val, 'accent1')
})

test('common shape names that OOXML does not have are translated', async () => {
	const deck = await makeSlide(slide => {
		slide.addShape('oval', pos)
		slide.addShape('roundedRectangle', pos)
		slide.addShape('rectangle', pos)
		slide.addText('text', { ...pos, shape: 'oval' })
	})
	assert.deepEqual(findAll(deck.slide, 'a:prstGeom').map(node => node.attrs.prst), ['ellipse', 'roundRect', 'rect', 'ellipse'])
})

test('rectRadius uses the adjustment that the shape has', async () => {
	const deck = await makeSlide(slide => {
		for (const name of ['roundRect', 'round2SameRect', 'rect']) slide.addShape(name, { ...pos, rectRadius: 0.25 })
		slide.addShape('roundRect', { ...pos, h: 0, rectRadius: 0.25 })
	})
	const guides = findAll(deck.slide, 'a:avLst').map(node => node.children.map(({ attrs }) => `${attrs.name} ${attrs.fmla}`))
	assert.deepEqual(guides, [['adj val 25000'], ['adj1 val 25000'], [], []])
})

test('text in a line shape does not need line options', async () => {
	const deck = await makeSlide((slide, pptx) => { slide.addText('text', { ...pos, shape: pptx.ShapeType.line }) })
	assert.equal(find(deck.slide, 'a:prstGeom').attrs.prst, 'line')
})

test('image proportions are right when only one side is above 100', async () => {
	const crop = async (type, size) => {
		const deck = await makeSlide(slide => { slide.addImage({ x: 1, y: 1, ...size, data: PNG, sizing: { type, w: 4, h: 2 } }) })
		return find(deck.slide, 'a:srcRect').attrs
	}
	for (const type of ['contain', 'cover']) assert.deepEqual(await crop(type, { w: 290, h: 97 }), await crop(type, { w: 2.9, h: 0.97 }))
})

test('positions are whole numbers and sizes are never negative', async () => {
	const deck = await makeSlide(slide => {
		slide.addShape('rect', { x: 1000000.4, y: -0.5, w: -1, h: 500000.6 })
		slide.addTable([['a']], { x: 1000000.4, y: 1, w: 3000000.4, rowH: 300000.6 })
	})
	const box = name => { const node = find(deck.slide, name); return [find(node, 'a:off').attrs.x, find(node, 'a:off').attrs.y, find(node, 'a:ext').attrs.cx, find(node, 'a:ext').attrs.cy] }
	assert.deepEqual(box('p:sp'), ['1000000', '-457200', '0', '500001'])
	assert.deepEqual(box('p:graphicFrame').slice(0, 3), ['1000000', '914400', '3000000'])
	assert.equal(find(deck.slide, 'a:tr').attrs.h, '300001')
})
