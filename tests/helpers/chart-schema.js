/**
 * Children allowed in the elements of a chart, in the order required by the schema (ECMA-376, dml-chart.xsd).
 * PowerPoint does not open a chart that has other ones, or that has them in another order.
 */
'use strict'

const LABELS = 'numFmt spPr txPr dLblPos showLegendKey showVal showCatName showSerName showPercent showBubbleSize separator'
const AXIS = 'axId scaling delete axPos majorGridlines minorGridlines title numFmt majorTickMark minorTickMark tickLblPos spPr txPr crossAx crosses crossesAt'
const SERIES = 'idx order tx spPr'

const ORDER = {
	chartSpace: 'date1904 lang roundedCorners style clrMapOvr protection chart spPr txPr externalData printSettings userShapes extLst',
	chart: 'title autoTitleDeleted pivotFmts view3D floor sideWall backWall plotArea legend plotVisOnly dispBlanksAs showDLblsOverMax extLst',
	view3D: 'rotX hPercent rotY depthPercent rAngAx perspective',
	title: 'tx layout overlay spPr txPr',
	legend: 'legendPos legendEntry layout overlay spPr txPr',
	areaChart: 'grouping varyColors ser dLbls dropLines axId',
	barChart: 'barDir grouping varyColors ser dLbls gapWidth overlap serLines axId',
	bar3DChart: 'barDir grouping varyColors ser dLbls gapWidth gapDepth shape axId',
	bubbleChart: 'varyColors ser dLbls bubble3D bubbleScale showNegBubbles sizeRepresents axId',
	doughnutChart: 'varyColors ser dLbls firstSliceAng holeSize',
	lineChart: 'grouping varyColors ser dLbls dropLines hiLowLines upDownBars marker smooth axId',
	pieChart: 'varyColors ser dLbls firstSliceAng',
	radarChart: 'radarStyle varyColors ser dLbls axId',
	scatterChart: 'scatterStyle varyColors ser dLbls axId',
	'areaChart/ser': `${SERIES} pictureOptions dPt dLbls trendline errBars cat val`,
	'barChart/ser': `${SERIES} invertIfNegative pictureOptions dPt dLbls trendline errBars cat val shape`,
	'bar3DChart/ser': `${SERIES} invertIfNegative pictureOptions dPt dLbls trendline errBars cat val shape`,
	'bubbleChart/ser': `${SERIES} invertIfNegative dPt dLbls trendline errBars xVal yVal bubbleSize bubble3D`,
	'doughnutChart/ser': `${SERIES} explosion dPt dLbls cat val`,
	'lineChart/ser': `${SERIES} marker dPt dLbls trendline errBars cat val smooth`,
	'pieChart/ser': `${SERIES} explosion dPt dLbls cat val`,
	'radarChart/ser': `${SERIES} marker dPt dLbls cat val`,
	'scatterChart/ser': `${SERIES} marker dPt dLbls trendline errBars xVal yVal smooth`,
	marker: 'symbol size spPr',
	dPt: 'idx invertIfNegative marker bubble3D explosion spPr pictureOptions',
	dLbl: `idx delete layout tx ${LABELS} extLst`,
	dLbls: `dLbl delete ${LABELS} showLeaderLines leaderLines extLst`,
	scaling: 'logBase orientation max min',
	catAx: `${AXIS} auto lblAlgn lblOffset tickLblSkip tickMarkSkip noMultiLvlLbl`,
	dateAx: `${AXIS} auto lblOffset baseTimeUnit majorUnit majorTimeUnit minorUnit minorTimeUnit`,
	serAx: `${AXIS} tickLblSkip tickMarkSkip`,
	valAx: `${AXIS} crossBetween majorUnit minorUnit dispUnits`,
	cat: 'multiLvlStrRef numRef strRef',
	numRef: 'f numCache',
	numCache: 'formatCode ptCount pt',
	strCache: 'ptCount pt',
	lvl: 'pt',
}

/** Children that cannot be left out */
const REQUIRED = {
	barChart: 'barDir axId',
	bar3DChart: 'barDir axId',
	lineChart: 'grouping axId',
	radarChart: 'radarStyle axId',
	scatterChart: 'scatterStyle axId',
	ser: 'idx order',
	valAx: 'axId scaling axPos crossAx crossBetween',
}

/** Values accepted for the position of the data labels */
const LABEL_POSITIONS = {
	barChart: 'ctr inBase inEnd outEnd',
	bubbleChart: 'b ctr l r t',
	lineChart: 'b ctr l r t',
	pieChart: 'bestFit ctr inEnd outEnd',
	scatterChart: 'b ctr l r t',
}

const RANGES = { gapWidth: [0, 500], gapDepth: [0, 500], overlap: [-100, 100], holeSize: [10, 90], firstSliceAng: [0, 360], size: [2, 72], logBase: [2, 1000] }

/** Lists what is wrong in a chart. `root` is the parsed `c:chartSpace`. */
function chartProblems (root) {
	const problems = []

	;(function check (node, parents) {
		const name = node.name.slice(2)
		const chart = parents.find(parent => parent.endsWith('Chart'))
		const path = [...parents, name]
		const report = problem => problems.push(`<${path.join('/')}> ${problem}`)

		if (node.name.startsWith('c:')) {
			const children = node.children.map(child => child.name.replace(/^c:/, ''))
			const key = [3, 2, 1].map(depth => path.slice(-depth).join('/')).find(item => ORDER[item])
			if (key) {
				const order = ORDER[key].split(' ')
				children.filter(child => !order.includes(child)).forEach(child => report(`cannot have <${child}>`))
				const positions = children.filter(child => order.includes(child)).map(child => order.indexOf(child))
				positions.forEach((position, idx) => { if (idx > 0 && position < positions[idx - 1]) report(`has <${order[position]}> after <${order[positions[idx - 1]]}>`) })
			}
			for (const child of (REQUIRED[name] || '').split(' ')) if (child && !children.includes(child)) report(`needs <${child}>`)

			const { val } = node.attrs
			if (RANGES[name] && !(Number.isInteger(Number(val)) && val >= RANGES[name][0] && val <= RANGES[name][1])) report(`cannot be ${val}`)
			if (name === 'dLblPos') {
				if (!(LABEL_POSITIONS[chart] || '').split(' ').includes(val)) report(`cannot be ${val}`)
			}
			if (name === 'numCache' || name === 'strCache' || name === 'multiLvlStrCache') {
				const count = Number(node.children.find(child => child.name === 'c:ptCount')?.attrs.val)
				const points = node.children.flatMap(child => child.name === 'c:lvl' ? child.children : child).filter(child => child.name === 'c:pt')
				for (const point of points) {
					const text = point.children[0].text
					if (!(Number(point.attrs.idx) < count)) report(`has the point ${point.attrs.idx} but only ${count} points`)
					if (name === 'numCache' && (text === '' || !Number.isFinite(Number(text)))) report(`has "${text}" as a number`)
				}
			}
		}
		node.children.forEach(child => check(child, path))
	})(root, [])

	const plot = root.children.find(node => node.name === 'c:chart').children.find(node => node.name === 'c:plotArea')
	const charts = plot.children.filter(node => /Chart$/.test(node.name))
	const axes = plot.children.filter(node => /^c:(cat|val|date|ser)Ax$/.test(node.name))
	const value = (node, name) => node.children.find(child => child.name === name)?.attrs.val
	const defined = axes.map(node => value(node, 'c:axId'))
	const used = charts.flatMap(node => node.children.filter(child => child.name === 'c:axId').map(child => child.attrs.val))
	for (const id of used) if (!defined.includes(id)) problems.push(`axis ${id} is used but not defined`)
	for (const id of defined) if (!used.includes(id)) problems.push(`axis ${id} is defined but not used`)
	for (const node of axes) if (!defined.includes(value(node, 'c:crossAx'))) problems.push(`axis ${value(node, 'c:axId')} crosses an axis that is not defined`)
	for (const node of charts) {
		const count = node.children.filter(child => child.name === 'c:axId').length
		const expected = /pie|doughnut/.test(node.name) ? 0 : node.name === 'c:bar3DChart' ? 3 : 2
		if (count !== expected) problems.push(`${node.name} has ${count} axes instead of ${expected}`)
	}

	for (const name of ['c:idx', 'c:order']) {
		const ids = charts.flatMap(node => node.children.filter(child => child.name === 'c:ser').map(child => value(child, name)))
		if (new Set(ids).size !== ids.length) problems.push(`two series have the same ${name}`)
	}
	return problems
}

module.exports = { chartProblems }
