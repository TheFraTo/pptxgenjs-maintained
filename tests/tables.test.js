'use strict'

const test = require('node:test')
const assert = require('node:assert/strict')
const { childNames, find, findAll, makeDeck, makeSlide } = require('./helpers/deck.js')

const pos = { x: 1, y: 1, w: 6 }

/** Describes each cell: its text, `>` when it continues the cell on its left, `^` the one above. Checks that the grid is complete. */
function grid (table) {
	const width = findAll(table, 'a:gridCol').length
	const rows = findAll(table, 'a:tr')
	rows.forEach((row, rowIdx) => {
		assert.equal(row.children.length, width, `row ${rowIdx + 1} must have ${width} cells`)
		row.children.forEach(({ attrs }, colIdx) => {
			assert.ok(rowIdx + Number(attrs.rowSpan || 1) <= rows.length, 'a rowspan ends in the table')
			assert.ok(colIdx + Number(attrs.gridSpan || 1) <= width, 'a colspan ends in the table')
		})
	})
	return rows.map(row => row.children.map(cell => (cell.attrs.hMerge ? '>' : '') + (cell.attrs.vMerge ? '^' : '') + findAll(cell, 'a:t').map(node => node.text).join('')).join(' '))
}

const span = (text, colspan, rowspan) => ({ text, options: { colspan, rowspan } })

test('merged cells fill the grid', async () => {
	const deck = await makeSlide(slide => { slide.addTable([[span('A', 2, 2), 'B', span('C', 1, 3)], ['D'], ['E', 'F', 'G']], pos) })
	assert.deepEqual(grid(find(deck.slide, 'a:tbl')), ['A > B C', '^ >^ D ^', 'E F G ^'])
})

test('rows that are too short or too long still make a complete grid', async () => {
	const deck = await makeSlide(slide => { slide.addTable([['A'], ['B', 'C', 'D'], []], pos) })
	assert.deepEqual(grid(find(deck.slide, 'a:tbl')), ['A  ', 'B C D', '  '])
})

test('a rowspan that goes past the last row is cut', async () => {
	const deck = await makeSlide(slide => { slide.addTable([['A', 'B'], [span('C', 1, 4), 'D']], pos) })
	assert.deepEqual(grid(find(deck.slide, 'a:tbl')), ['A B', 'C D'])
})

test('tables with a rowspan can be auto-paged', async () => {
	const rows = [['Group', 'Item']]
	for (let idx = 0; idx < 60; idx++) rows.push(idx % 5 === 0 ? [span(`G${idx}`, 1, 5), `I${idx}`] : [`I${idx}`])
	const deck = await makeDeck(pptx => { pptx.addSlide().addTable(rows, { ...pos, autoPage: true }) })
	const slides = Object.keys(deck.xml).filter(name => /^ppt\/slides\/slide\d+\.xml$/.test(name))
	assert.ok(slides.length > 1)
	for (const name of slides) grid(find(deck.xml[name], 'a:tbl'))
})

test('cell margins that are not usable fall back to the default ones', async () => {
	const deck = await makeSlide(slide => {
		slide.addTable([['default']], pos)
		for (const margin of ['wide', { top: 1 }, [], [undefined, null, NaN, 'x']]) slide.addTable([[{ text: 'a', options: { margin } }]], pos)
	})
	const margins = findAll(deck.slide, 'a:tcPr').map(({ attrs }) => [attrs.marL, attrs.marR, attrs.marT, attrs.marB].join())
	assert.deepEqual(margins, Array(5).fill(margins[0]))
})

test('missing cell margins count as zero', async () => {
	const deck = await makeSlide(slide => { slide.addTable([[{ text: 'a', options: { margin: [0.1, 0.1] } }]], pos) })
	const { attrs } = find(deck.slide, 'a:tcPr')
	assert.deepEqual([attrs.marT, attrs.marR, attrs.marB, attrs.marL], ['91440', '91440', '0', '0'])
})

test('cell margins in points can start with a zero', async () => {
	const deck = await makeSlide(slide => { slide.addTable([[{ text: 'a', options: { margin: [0, 5, 0, 10] } }]], pos) })
	const { attrs } = find(deck.slide, 'a:tcPr')
	assert.deepEqual([attrs.marT, attrs.marR, attrs.marB, attrs.marL], ['0', '63500', '0', '127000'])
})

test('two auto-paged tables sharing their options start at the same height', async () => {
	const rows = count => Array.from({ length: count }, (_row, idx) => [`row ${idx}`])
	const deck = await makeDeck(pptx => {
		const slide = pptx.addSlide()
		const opts = { y: 3, w: 3, autoPage: true }
		slide.addTable(rows(40), Object.assign(opts, { x: 1 }))
		slide.addTable(rows(3), Object.assign(opts, { x: 5 }))
	})
	const tops = findAll(deck.xml['ppt/slides/slide1.xml'], 'p:xfrm').map(node => find(node, 'a:off').attrs.y)
	assert.deepEqual(tops, ['2743200', '2743200'])
})

test('rows are paged with the real width of the merged cells', async () => {
	const text = 'word '.repeat(60).trim()
	const slides = async (row, colW) => {
		const deck = await makeDeck(pptx => { pptx.addSlide().addTable(Array.from({ length: 12 }, () => row), { x: 0.5, y: 0.5, colW, autoPage: true }) })
		return childNames(find(deck.xml['ppt/presentation.xml'], 'p:sldIdLst')).length
	}
	assert.equal(await slides([span('a', 2), span(text, 2)], [2, 2, 2, 2]), await slides(['a', text], [4, 4]))
	assert.equal(await slides([span(text, 2), 'a', 'a'], [2, 2, 2, 2]), await slides([text, 'a', 'a'], [4, 2, 2]))
})

test('cell margins in inches can be one inch or more', async () => {
	const deck = await makeSlide(slide => { slide.addTable([[{ text: 'a', options: { margin: [0.1, 1, 0.1, 1.5] } }]], pos) })
	const { marL, marR, marT, marB } = find(deck.slide, 'a:tcPr').attrs
	assert.deepEqual([marT, marR, marB, marL], ['91440', '914400', '91440', '1371600'])
})

test('auto-paging: a table that starts at the bottom of the slide goes to the next one', async () => {
	const deck = await makeDeck(pptx => { pptx.addSlide().addTable([['a'], ['b']], { x: 0.5, y: 5.4, w: 9, autoPage: true }) })
	assert.equal(findAll(deck.xml['ppt/slides/slide2.xml'], 'a:tr').length, 2)
})

test('auto-paging: margins in points of the table are measured in points', async () => {
	const count = async options => Object.keys((await makeDeck(pptx => {
		pptx.addSlide().addTable(Array.from({ length: 10 }, () => ['a']), { x: 1, y: 1, w: 4, autoPage: true, ...options })
	})).parts).filter(name => /slides\/slide\d+\.xml$/.test(name)).length
	assert.equal(await count({ margin: 5 }), await count({ margin: 5 / 72 }))
})
