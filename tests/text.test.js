'use strict'

const test = require('node:test')
const assert = require('node:assert/strict')
const { childNames, find, findAll, makeDeck, makeSlide } = require('./helpers/deck.js')

const pos = { x: 1, y: 1, w: 4, h: 2 }

/** Order required by the `a:rPr` schema: PowerPoint repairs the file when it is not respected. */
const RUN_ORDER = ['a:ln', 'a:solidFill', 'a:effectLst', 'a:highlight', 'a:uFill', 'a:latin', 'a:ea', 'a:cs', 'a:hlinkClick']

const paragraphs = deck => findAll(deck.slide, 'a:p')

test('a paragraph has one set of properties, before its runs', async () => {
	const deck = await makeSlide(slide => {
		slide.addText([{ text: 'one ' }, { text: 'two ', options: { bold: true } }, { text: 'three' }], { ...pos, align: 'center' })
		slide.addTable([[{ text: [{ text: 'one ' }, { text: 'two', options: { bold: true } }] }]], pos)
	})
	for (const paragraph of paragraphs(deck)) {
		const names = childNames(paragraph)
		assert.equal(names.indexOf('a:pPr'), 0)
		assert.equal(names.lastIndexOf('a:pPr'), 0)
	}
	assert.equal(find(paragraphs(deck)[0], 'a:pPr').attrs.algn, 'ctr')
})

test('a soft break stays between its two runs', async () => {
	const deck = await makeSlide(slide => { slide.addText([{ text: 'one' }, { text: 'two', options: { softBreakBefore: true } }], pos) })
	assert.deepEqual(childNames(paragraphs(deck)[0]), ['a:pPr', 'a:r', 'a:br', 'a:r', 'a:endParaRPr'])
})

test('paragraph properties set on a later run are kept', async () => {
	const deck = await makeSlide(slide => {
		slide.addText([{ text: 'one ' }, { text: 'two', options: { paraSpaceAfter: 6, lineSpacing: 20, breakLine: true } }, { text: 'three' }], pos)
	})
	const [first, second] = paragraphs(deck).map(paragraph => find(paragraph, 'a:pPr'))
	assert.equal(find(find(first, 'a:spcAft'), 'a:spcPts').attrs.val, '600')
	assert.equal(find(find(first, 'a:lnSpc'), 'a:spcPts').attrs.val, '2000')
	assert.equal(find(second, 'a:spcAft'), undefined)
})

test('run properties are in the order of the schema', async () => {
	const deck = await makeSlide(slide => {
		slide.addText([{
			text: 'text',
			options: {
				outline: { size: 1, color: 'FF0000' }, color: '00FF00', highlight: 'FFFF00', underline: { style: 'sng', color: '0000FF' },
				glow: { size: 5, color: 'FF00FF', opacity: 0.5 }, fontFace: 'Arial', hyperlink: { url: 'https://example.com' },
			},
		}], pos)
	})
	assert.deepEqual(childNames(find(deck.slide, 'a:rPr')), RUN_ORDER)
})

test('highlight and glow do not need a color or a font', async () => {
	const deck = await makeDeck(pptx => {
		pptx.defineSlideMaster({ title: 'M', objects: [{ placeholder: { options: { name: 'body', type: 'body', ...pos }, text: '' } }] })
		pptx.addSlide({ masterName: 'M' }).addText([{ text: 'a', options: { highlight: 'FFFF00', glow: { size: 5, color: 'FF00FF', opacity: 0.5 } } }], { placeholder: 'body' })
	})
	const names = childNames(find(deck.xml['ppt/slides/slide1.xml'], 'a:rPr'))
	assert.ok(names.includes('a:highlight') && names.includes('a:effectLst'))
})

test('bullet type "bullet" gives a bullet', async () => {
	const deck = await makeSlide(slide => { slide.addText([{ text: 'a', options: { bullet: { type: 'bullet' } } }], pos) })
	assert.ok(find(deck.slide, 'a:buChar'))
})

test('indent levels stop at the last one PowerPoint has', async () => {
	const deck = await makeSlide(slide => { slide.addText([{ text: 'a', options: { bullet: true, indentLevel: 12 } }], pos) })
	assert.equal(find(deck.slide, 'a:pPr').attrs.lvl, '8')
})

test('each bullet starts a paragraph, also when the text is aligned', async () => {
	const deck = await makeSlide(slide => {
		slide.addText([{ text: 'a', options: { bullet: true } }, { text: 'b', options: { bullet: true } }], { ...pos, align: 'left' })
	})
	assert.equal(paragraphs(deck).length, 2)
})

test('rtlMode and tabStops of the text box apply to each paragraph', async () => {
	const deck = await makeSlide(slide => {
		slide.addText([{ text: 'a', options: { breakLine: true } }, { text: 'b' }], { ...pos, rtlMode: true, tabStops: [{ position: 1 }] })
	})
	for (const paragraph of paragraphs(deck)) {
		assert.equal(find(paragraph, 'a:pPr').attrs.rtl, '1')
		assert.ok(find(paragraph, 'a:tab'))
	}
})

test('runs of a bullet stay together in an aligned text that uses breakLine', async () => {
	const deck = await makeSlide(slide => {
		slide.addText([
			{ text: 'Bold:', options: { bullet: true, bold: true } },
			{ text: ' rest', options: { bullet: true, breakLine: true } },
			{ text: 'next', options: { bullet: true } },
		], { ...pos, align: 'left' })
	})
	assert.deepEqual(findAll(deck.slide, 'a:p').map(node => findAll(node, 'a:t').map(({ text }) => text).join('')), ['Bold: rest', 'next'])
})

for (const type of ['number', 'NUMBER']) {
	test(`bullet type "${type}" makes a numbered list`, async () => {
		const deck = await makeSlide(slide => { slide.addText('a', { ...pos, bullet: { type, style: 'romanLcPeriod', numberStartAt: 3 } }) })
		assert.deepEqual(find(deck.slide, 'a:buAutoNum').attrs, { type: 'romanLcPeriod', startAt: '3' })
	})
}

test('a link of the whole text box, with several runs', async () => {
	const deck = await makeDeck(pptx => {
		const options = { ...pos, hyperlink: { url: 'https://example.com' } }
		pptx.defineSlideMaster({ title: 'M', objects: [{ text: { text: 'a', options } }] })
		pptx.addSlide({ masterName: 'M' }).addText([{ text: 'a' }, { text: 'b', options: { bold: true } }], options)
	})
	for (const part of ['ppt/slides/slide1.xml', 'ppt/slideLayouts/slideLayout2.xml']) assert.ok(find(deck.xml[part], 'a:hlinkClick'), part)
})

test('`fit` wins over `autoFit`: there is one kind of fit', async () => {
	const deck = await makeSlide(slide => { slide.addText('a', { ...pos, fit: 'shrink', autoFit: true }) })
	assert.deepEqual(childNames(find(deck.slide, 'a:bodyPr')), ['a:normAutofit'])
})
