'use strict'

const test = require('node:test')
const assert = require('node:assert/strict')
const { childNames, find, findAll, makeSlide, partName, readCells } = require('./helpers/deck.js')

const pos = { x: 1, y: 1, w: 6, h: 4 }
const LABELS = ['Jan', 'Feb', 'Mar']
const SERIES = [{ name: 'One', labels: LABELS, values: [1, 0, -3] }, { name: 'Two', labels: LABELS, values: [4, null, 6] }]
const POINTS = [{ name: 'X-Axis', values: [1, 2, 3] }, { name: 'Y1', labels: LABELS, values: [0, 5, 6], sizes: [1, 0, 3] }, { name: 'Y2', labels: LABELS, values: [7, 8], sizes: [1, 2] }]
const TYPES = ['area', 'bar', 'bar3D', 'bubble', 'bubble3D', 'doughnut', 'line', 'pie', 'radar', 'scatter']
const dataFor = type => /bubble|scatter/.test(type) ? POINTS : SERIES

/** Adds one chart. Returns the parsed chart as `chart` and the cells of its workbook as `cells`. The helper checks both. */
async function makeChart (type, data, opts) {
	const deck = await makeSlide(slide => { slide.addChart(type, data, { ...pos, ...opts }) })
	const workbook = Object.values(deck.workbooks)[0]
	return { chart: deck.xml[partName(deck, 'ppt/charts/')], cells: readCells(workbook), workbook }
}

const combo = (first, second, options = {}) => [
	{ type: first, data: dataFor(first), options: {} },
	{ type: second, data: dataFor(second), options: { secondaryValAxis: true, secondaryCatAxis: true, ...options } },
]
const values = (node, name) => findAll(node, name).map(({ attrs }) => attrs.val)

/** Checks that the cache of each reference has what the workbook has in these cells. */
function checkReferences ({ chart, cells }) {
	const refs = ['c:numRef', 'c:strRef'].flatMap(name => findAll(chart, name))
	assert.ok(refs.length > 0)
	for (const ref of refs) {
		const formula = find(ref, 'c:f').text
		const [, col, first] = /^Sheet1!\$([A-Z]+)\$(\d+)(:\$\1\$\d+)?$/.exec(formula)
		const count = Number(find(ref, 'c:ptCount').attrs.val)
		const points = new Map(findAll(ref, 'c:pt').map(node => [Number(node.attrs.idx), find(node, 'c:v').text]))
		for (let idx = 0; idx < count; idx++) {
			assert.equal(String(cells[`${col}${Number(first) + idx}`] ?? ''), points.get(idx) ?? '', `${formula}, point ${idx}`)
		}
	}
}

for (const type of TYPES) {
	test(`${type}: valid with the default options`, async () => {
		checkReferences(await makeChart(type, dataFor(type)))
	})

	test(`${type}: valid with every option`, async () => {
		for (const barGrouping of ['clustered', 'stacked', 'percentStacked', 'standard']) {
			for (const dataLabelPosition of ['b', 'bestFit', 'ctr', 'inBase', 'inEnd', 'l', 'outEnd', 'r', 't']) {
				await makeChart(type, dataFor(type), {
					barGrouping, dataLabelPosition, dataLabelBkgrdColors: true, showLabel: true, showValue: true, showLeaderLines: true, showSerName: true, showPercent: true,
					shadow: { type: 'inner', color: 'accent1' }, chartColors: ['accent1', 'transparent', '#ff0000'], invertedColors: ['accent2'], dataBorder: { pt: 1, color: 'FF0000' },
					catGridLine: { color: 'accent1' }, valGridLine: { color: '#00FF00' }, serGridLine: { style: 'dash' },
					catAxisLabelFrequency: 2, catAxisMajorUnit: 1, catAxisMinorUnit: 1, catAxisMaxVal: 9, catAxisMinVal: 0, showCatAxisTitle: true, catAxisMultiLevelLabels: true,
					valAxisLogScaleBase: 10, valAxisMajorUnit: 1, valAxisDisplayUnit: 'thousands', valAxisDisplayUnitLabel: true, showValAxisTitle: true, valAxisCrossesAt: 1, catAxisCrossesAt: 1,
					serAxisLabelFrequency: '2', serLabelFormatCode: '0', serAxisBaseTimeUnit: 'days', serAxisMajorTimeUnit: 'days', serAxisMajorUnit: 1, serAxisMinorUnit: 1, showSerAxisTitle: true,
					showDataTable: true, showLegend: true, showTitle: true, title: 'Title', layout: { x: 0.1, y: 0.1, w: 0.8, h: 0.8 }, holeSize: 5, firstSliceAng: 400, lineDataSymbolSize: 100, lineSmooth: true,
					barGapWidthPct: 900, barGapDepthPct: 900, barOverlapPct: 200,
				})
			}
		}
	})
}

test('scatter: custom labels keep the default font of PowerPoint without options for it', async () => {
	const { chart } = await makeChart('scatter', POINTS, { showLabel: true })
	assert.deepEqual(Object.keys(find(chart, 'a:rPr').attrs), ['lang', 'dirty'])
})

test('scatter: valid with each kind of label', async () => {
	for (const dataLabelFormatScatter of ['custom', 'customXY', 'XY']) {
		const { chart } = await makeChart('scatter', POINTS, { showLabel: true, dataLabelFormatScatter, dataLabelFontSize: 6, dataLabelFontFace: 'Roboto', dataLabelColor: 'FF0000' })
		const labels = findAll(find(chart, 'c:ser'), 'c:dLbls')[0]
		const fonts = ['a:rPr', 'a:defRPr'].flatMap(name => findAll(labels, name))
		assert.ok(fonts.length > 0)
		for (const font of fonts) {
			assert.equal(font.attrs.sz, '600')
			assert.equal(find(font, 'a:latin').attrs.typeface, 'Roboto')
		}
	}
	await makeChart('scatter', [POINTS[0], { name: 'no labels', values: [1, 2, 3] }], { showLabel: true })
})

test('an unknown chart type is refused, with the list of the known ones', async () => {
	for (const type of [undefined, 'columns', [{ type: 'bars', data: SERIES, options: {} }]]) {
		await assert.rejects(makeChart(type, SERIES), /chart type.*bar3D/)
	}
})

test('a chart without data is refused', async () => {
	await assert.rejects(makeChart('bar', []), /at least one series/)
})

test('chart types that PowerPoint cannot combine are refused', async () => {
	for (const type of ['bar3D', 'bubble', 'bubble3D']) await assert.rejects(makeChart(combo('line', type), []), /cannot be combined/)
})

test('combo: the axes of a secondary chart exist, whatever options are given', async () => {
	const axes = {
		none: {},
		values: { valAxes: [{ valAxisTitle: 'left' }, { valAxisTitle: 'right' }] },
		both: { valAxes: [{}, {}], catAxes: [{}, { catAxisHidden: true }] },
	}
	for (const opts of Object.values(axes)) {
		for (const options of [{}, { secondaryCatAxis: false }, { secondaryValAxis: false }]) {
			const result = await makeChart(combo('bar', 'line', options), [], opts)
			checkReferences(result)
			assert.equal(findAll(result.chart, 'c:valAx').length, 2)
			assert.deepEqual(values(result.chart, 'c:delete').filter(val => val === '1'), ['1'])
		}
	}
})

test('combo: charts on the main axes do not get other ones', async () => {
	const { chart } = await makeChart(combo('bar', 'line', { secondaryCatAxis: false, secondaryValAxis: false }), [])
	assert.equal(findAll(chart, 'c:valAx').length, 1)
})

test('combo: a scatter chart has its own columns and two value axes', async () => {
	for (const types of [['bar', 'scatter'], ['scatter', 'bar']]) {
		const result = await makeChart(combo(...types), [], { showLabel: true })
		checkReferences(result)
		assert.deepEqual([findAll(result.chart, 'c:valAx').length, findAll(result.chart, 'c:catAx').length], [3, 1])
	}
})

test('combo: a pie uses its own column', async () => {
	checkReferences(await makeChart(combo('bar', 'pie'), []))
})

test('combo: label positions are checked for each chart', async () => {
	const positions = async (dataLabelPosition, options) => {
		const { chart } = await makeChart(combo('bar', 'line', options), [], { dataLabelPosition, showValue: true })
		return [find(chart, 'c:barChart'), find(chart, 'c:lineChart')].map(node => [...new Set(values(node, 'c:dLblPos'))].join())
	}
	assert.deepEqual(await positions('inEnd'), ['inEnd', ''])
	assert.deepEqual(await positions('t'), ['', 't'])
	assert.deepEqual(await positions('outEnd', { dataLabelPosition: 'b' }), ['outEnd', 'b'])
})

test('bar: labels can be outside of the bars, unless they are stacked', async () => {
	const position = async barGrouping => find((await makeChart('bar', SERIES, { barGrouping, dataLabelPosition: 'outEnd' })).chart, 'c:dLblPos')?.attrs.val
	assert.equal(await position('clustered'), 'outEnd')
	assert.equal(await position('stacked'), undefined)
})

test('area: a grouping of 100% is kept', async () => {
	assert.deepEqual(values((await makeChart('area', SERIES, { barGrouping: 'percentStacked' })).chart, 'c:grouping'), ['percentStacked'])
})

test('an axis can cross at zero', async () => {
	const { chart } = await makeChart('scatter', POINTS, { valAxisCrossesAt: 0, catAxisCrossesAt: 0 })
	assert.deepEqual(values(chart, 'c:crossesAt'), ['0', '0'])
})

test('3D bars have their series axis when `valAxes` is given', async () => {
	assert.equal(findAll((await makeChart('bar3D', SERIES, { valAxes: [{ valAxisTitle: 'a' }], catAxes: [{}] })).chart, 'c:serAx').length, 1)
})

test('colors are repeated in the same order when there are not enough of them', async () => {
	const color = node => find(find(node, 'c:spPr'), 'a:srgbClr').attrs.val
	const chartColors = ['FF0000', '00FF00']
	const series = Array.from({ length: 5 }, (_item, idx) => ({ name: `S${idx}`, labels: LABELS, values: [1, 2, 3] }))
	const line = await makeChart('line', series, { chartColors })
	const pie = await makeChart('pie', [{ name: 'S', labels: ['a', 'b', 'c', 'd', 'e'], values: [1, 2, 3, 4, 5] }], { chartColors })
	const expected = ['FF0000', '00FF00', 'FF0000', '00FF00', 'FF0000']
	assert.deepEqual(findAll(line.chart, 'c:ser').map(node => color(find(node, 'c:marker'))), expected)
	assert.deepEqual(findAll(pie.chart, 'c:dPt').map(color), expected)
})

test('scatter: both axes have their own number format', async () => {
	const formats = async opts => findAll((await makeChart('scatter', POINTS, opts)).chart, 'c:valAx').map(node => find(node, 'c:numFmt').attrs).map(attrs => [attrs.formatCode, attrs.sourceLinked].join())
	assert.deepEqual(await formats({ catLabelFormatCode: '0.0', valAxisLabelFormatCode: '0%' }), ['0.0,0', '0%,0'])
	assert.deepEqual(await formats({ valAxisLabelFormatCode: '0%' }), ['0%,0', '0%,0'])
})

test('pie: default labels use the font of the options', async () => {
	for (const type of ['pie', 'doughnut']) {
		const { chart } = await makeChart(type, SERIES.slice(0, 1), { dataLabelFontFace: 'Roboto', dataLabelFontSize: 12, dataLabelColor: 'FF0000' })
		const labels = find(chart, 'c:dLbls')
		const font = find(labels.children.find(node => node.name === 'c:txPr'), 'a:defRPr')
		assert.deepEqual([font.attrs.sz, find(font, 'a:latin').attrs.typeface, find(font, 'a:srgbClr').attrs.val], ['1200', 'Roboto', 'FF0000'])
	}
})

test('categories are simple labels, unless they have several levels', async () => {
	const flat = await makeChart('bar', SERIES)
	assert.deepEqual(childNames(find(flat.chart, 'c:cat')), ['c:strRef'])

	const labels = [['Gear', 'Bearing', 'Motor', 'Switch'], ['Mech', '', '', 'Elec']]
	const levels = await makeChart('bar', [{ name: 'West', labels, values: [11, 0, 3, 4] }, { name: 'East', labels, values: [5, 6, 7, 8] }])
	assert.equal(find(levels.chart, 'c:multiLvlStrRef').children[0].text, 'Sheet1!$A$2:$B$5')
	assert.deepEqual(findAll(levels.chart, 'c:lvl').slice(0, 2).map(node => node.children.map(pt => `${pt.attrs.idx} ${find(pt, 'c:v').text}`)), [
		['0 Gear', '1 Bearing', '2 Motor', '3 Switch'], ['0 Mech', '3 Elec'],
	])
	assert.deepEqual(levels.cells, { C1: 'West', D1: 'East', A2: 'Mech', B2: 'Gear', C2: 11, D2: 5, B3: 'Bearing', C3: 0, D3: 6, B4: 'Motor', C4: 3, D4: 7, A5: 'Elec', B5: 'Switch', C5: 4, D5: 8 })
	checkReferences({ ...levels, chart: { children: findAll(levels.chart, 'c:val') } })
})

test('categories are dates only when all of them are numbers', async () => {
	const opts = { catLabelFormatCode: 'yyyy-mm', catAxisBaseTimeUnit: 'months', catAxisMajorTimeUnit: 'months', catAxisMinorTimeUnit: 'days', catAxisMajorUnit: 1, catAxisMinorUnit: 1, catAxisLabelFrequency: 2 }
	const dates = await makeChart('line', [{ name: 'S', labels: ['42736', 42767], values: [1, 2] }], opts)
	assert.ok(find(dates.chart, 'c:dateAx'))
	assert.deepEqual(dates.cells, { B1: 'S', A2: 42736, B2: 1, A3: 42767, B3: 2 })
	checkReferences(dates)

	const names = await makeChart('line', SERIES, opts)
	assert.ok(find(names.chart, 'c:catAx'))
	checkReferences(names)
})

test('the workbook has the data of the chart, zeros included', async () => {
	assert.deepEqual((await makeChart('bar', SERIES)).cells, { B1: 'One', C1: 'Two', A2: 'Jan', B2: 1, C2: 4, A3: 'Feb', B3: 0, A4: 'Mar', B4: -3, C4: 6 })
	assert.deepEqual((await makeChart('scatter', POINTS)).cells, { A1: 'X-Values', B1: 'Y1', C1: 'Y2', A2: 1, B2: 0, C2: 7, A3: 2, B3: 5, C3: 8, A4: 3, B4: 6 })
	assert.deepEqual((await makeChart('bubble', POINTS)).cells, { A1: 'X-Values', B1: 'Y1', C1: 'Size1', D1: 'Y2', E1: 'Size2', A2: 1, B2: 0, C2: 1, D2: 7, E2: 1, A3: 2, B3: 5, C3: 0, D3: 8, E3: 2, A4: 3, B4: 6, C4: 3 })
})

test('the workbook has no table that its sheet does not use', async () => {
	assert.deepEqual(Object.keys((await makeChart('bar', SERIES)).workbook.parts).filter(name => /table/i.test(name)), [])
})

test('uneven data: missing labels, values or sizes', async () => {
	for (const type of ['bar', 'line', 'pie', 'area', 'radar']) {
		checkReferences(await makeChart(type, [{ name: 'S', labels: ['a'], values: [1, 2, 3] }]))
		checkReferences(await makeChart(type, [{ name: 'S', labels: ['a', '', 'c'], values: ['1', '', NaN] }]))
		checkReferences(await makeChart(type, [{ name: 'S', labels: ['a', 'b'], values: [1, 2] }, { name: 'T', values: [3, 4] }]))
		checkReferences(await makeChart(type, [{ values: [1, 2] }]))
	}
	checkReferences(await makeChart('bubble', [{ name: 'X', values: [1, 2] }, { name: 'Y', values: [1, 2] }]))
})

test('one series with many categories, stacked', async () => {
	const labels = Array.from({ length: 60 }, (_item, idx) => String(201401 + idx))
	checkReferences(await makeChart('bar', [{ name: 'S', labels, values: labels.map((_label, idx) => idx % 3 ? idx : undefined) }], { barGrouping: 'stacked', barDir: 'col' }))
})

test('data labels show what the options ask for, with their font', async () => {
	for (const type of ['bar', 'line', 'pie', 'doughnut']) {
		for (const option of ['showValue', 'showPercent', 'showLabel', 'showSerName'].filter(name => !['showPercent', 'showLabel'].includes(name) || ['pie', 'doughnut'].includes(type))) {
			const options = { showValue: false, showPercent: false, showLabel: false, showSerName: false, [option]: true, dataLabelFontBold: true, dataLabelColor: 'FF0000', dataLabelFontSize: 20 }
			const { chart } = await makeChart(type, SERIES, options)
			const labels = find(chart, 'c:dLbls')
			const name = { showValue: 'c:showVal', showPercent: 'c:showPercent', showLabel: 'c:showCatName', showSerName: 'c:showSerName' }[option]
			assert.equal(find(labels, name).attrs.val, '1', `${type} ${option}`)
			const font = find(labels, 'a:defRPr')
			assert.deepEqual([font.attrs.b, font.attrs.sz, find(font, 'a:srgbClr').attrs.val], ['1', '2000', 'FF0000'], type)
		}
	}
})
