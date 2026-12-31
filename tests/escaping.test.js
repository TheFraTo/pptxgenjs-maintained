'use strict'

const test = require('node:test')
const assert = require('node:assert/strict')
const { PNG, find, findAll, makeDeck, makeSlide, partName } = require('./helpers/deck.js')

const RAW = 'R&D <"it\'s">'
const pos = { x: 1, y: 1, w: 4, h: 2 }

test('presentation properties are escaped', async () => {
	const deck = await makeDeck(pptx => {
		pptx.title = pptx.subject = pptx.author = pptx.company = pptx.revision = RAW
		pptx.theme = { headFontFace: RAW, bodyFontFace: RAW }
		pptx.addSection({ title: RAW })
		pptx.addSlide({ sectionTitle: RAW })
	})
	assert.equal(find(deck.xml['docProps/app.xml'], 'Company').text, RAW)
	assert.equal(find(deck.xml['docProps/core.xml'], 'cp:revision').text, RAW)
	assert.equal(find(deck.xml['ppt/theme/theme1.xml'], 'a:latin').attrs.typeface, RAW)
})

test('font names and languages are escaped in text, tables and slide numbers', async () => {
	const deck = await makeSlide(slide => {
		slide.slideNumber = { x: 1, y: 5, fontFace: RAW }
		slide.addText('text', { ...pos, fontFace: RAW, lang: RAW })
		slide.addText([{ text: 'run', options: { fontFace: RAW } }], pos)
		slide.addTable([[{ text: 'cell', options: { fontFace: RAW, lang: RAW } }, { text: '', options: { fontFace: RAW } }]], pos)
	})
	const fonts = new Set(findAll(deck.slide, 'a:latin').map(node => node.attrs.typeface))
	assert.deepEqual([...fonts], [RAW])
})

test('links are escaped for text, images, shapes and online media', async () => {
	const url = 'https://example.com/?a=1&b="2"&c=<3>'
	const deck = await makeSlide(slide => {
		slide.addText([{ text: 'link', options: { hyperlink: { url, tooltip: RAW } } }], pos)
		slide.addImage({ data: PNG, ...pos, altText: RAW, hyperlink: { url, tooltip: RAW } })
		slide.addShape('rect', { ...pos, hyperlink: { url, tooltip: RAW } })
		slide.addMedia({ type: 'online', link: url, ...pos })
	})
	const targets = deck.xml['ppt/slides/_rels/slide1.xml.rels'].children.filter(rel => rel.attrs.TargetMode === 'External').map(rel => rel.attrs.Target)
	assert.deepEqual(targets, Array(4).fill(url))
})

test('object names are escaped once, even when the options object is reused', async () => {
	const deck = await makeSlide((slide, pptx) => {
		const opts = { ...pos, objectName: RAW }
		for (let idx = 0; idx < 2; idx++) {
			slide.addText('text', opts)
			slide.addShape('rect', opts)
			slide.addTable([['a']], opts)
			slide.addChart(pptx.ChartType.bar, [{ name: 'S', labels: ['a'], values: [1] }], opts)
		}
	})
	const names = findAll(deck.slide, 'p:cNvPr').slice(1).map(node => node.attrs.name)
	assert.deepEqual(names, Array(8).fill(RAW))
})

test('names of auto-paged tables and unused placeholders are escaped once', async () => {
	const deck = await makeDeck(pptx => {
		pptx.defineSlideMaster({ title: 'M', objects: [{ placeholder: { options: { name: 'body', type: 'body', ...pos, objectName: RAW }, text: '' } }] })
		pptx.addSlide({ masterName: 'M' }).addTable(Array.from({ length: 60 }, () => ['a']), { ...pos, objectName: RAW, autoPage: true })
	})
	for (const num of [1, 2]) {
		const names = findAll(deck.xml[`ppt/slides/slide${num}.xml`], 'p:cNvPr').slice(1).map(node => node.attrs.name)
		assert.deepEqual(names, [RAW, RAW])
	}
})

test('characters that XML forbids are dropped from text', async () => {
	const deck = await makeSlide(slide => { slide.addText('a\u0000\u0008\u000B\u001Fb\uFFFE\uFFFFc\uD83Dd\uDE00e \u{1F600}\tz', pos) })
	assert.equal(find(deck.slide, 'a:t').text, 'abcde \u{1F600}\tz')
})

for (const type of ['bar', 'bar3d', 'line', 'area', 'pie', 'doughnut', 'radar', 'scatter', 'bubble']) {
	test(`names, labels, fonts and formats are escaped in a ${type} chart`, async () => {
		const series = type === 'scatter' || type === 'bubble'
			? [{ name: RAW, values: [1, 2] }, { name: RAW, values: [3, 4], sizes: [5, 6], labels: [RAW, RAW] }]
			: [{ name: RAW, labels: [RAW, 'b'], values: [1, 2] }]
		const deck = await makeSlide((slide, pptx) => {
			slide.addChart(pptx.ChartType[type], series, {
				...pos,
				altText: RAW,
				lang: RAW,
				title: RAW, showTitle: true, titleFontFace: RAW,
				showLegend: true, legendFontFace: RAW,
				showValue: true, showLabel: true, dataLabelFontFace: RAW, dataLabelFormatCode: '#,##0" <&>"',
				catAxisLabelFontFace: RAW, catAxisTitleFontFace: RAW, catAxisTitle: RAW, showCatAxisTitle: true, catLabelFormatCode: '0" <&>"',
				valAxisLabelFontFace: RAW, valAxisTitleFontFace: RAW, valAxisTitle: RAW, showValAxisTitle: true, valAxisLabelFormatCode: '0" <&>"',
				serAxisLabelFontFace: RAW, serAxisTitle: RAW, showSerAxisTitle: true,
				valLabelFormatCode: '0" <&>"',
				showDataTable: true, dataTableFormatCode: '0" <&>"',
			})
		})
		assert.equal(find(find(deck.xml[partName(deck, 'ppt/charts/')], 'c:title'), 'a:t').text, RAW)
	})
}

test('options that expect a name or a number cannot add XML', async () => {
	const bad = 'zz"><x/>'
	await makeSlide((slide, pptx) => {
		slide.slideNumber = { x: 1, y: 5, valign: bad }
		slide.addText([{ text: 'a', options: { underline: { style: bad }, strike: bad, bullet: { type: 'number', style: bad, startAt: bad }, tabStops: [{ position: 1, alignment: bad }] } }], { ...pos, vert: bad })
		slide.addText('a', { ...pos, underline: bad })
		slide.addShape(bad, { ...pos, line: { color: 'FF0000', dashType: bad, beginArrowType: bad, endArrowType: bad } })
		slide.addTable([[{ text: 'a', options: { valign: bad, textDirection: bad } }]], pos)
		const axes = {}
		for (const axis of ['cat', 'val', 'ser']) {
			for (const name of ['Orientation', 'MinVal', 'MaxVal', 'MajorTickMark', 'MinorTickMark', 'LabelPos', 'LineStyle', 'CrossesAt', 'LabelFrequency', 'DisplayUnit', 'MajorUnit']) axes[`${axis}Axis${name}`] = bad
		}
		for (const type of ['bar', 'bar3d', 'line', 'scatter', 'radar']) {
			slide.addChart(pptx.ChartType[type], [{ name: 'X', labels: ['a', 'b'], values: [1, 2] }, { name: 'Y', labels: ['a', 'b'], values: [1, 2] }], { ...pos, ...axes, lineDash: bad })
		}
	}).then(({ parts }) => {
		for (const [name, data] of Object.entries(parts)) assert.ok(!/<x\/>/.test(data.toString()), name)
	})
})
