/**
 * Builds a presentation, unzips it, and checks the package the way PowerPoint does:
 * a file that fails here is a file that opens with "PowerPoint found a problem with content".
 */
'use strict'

const path = require('node:path')
const assert = require('node:assert/strict')
const JSZip = require('jszip')
const { SaxesParser } = require('saxes')
const { chartProblems } = require('./chart-schema.js')
const PptxGenJS = require('../../src/bld/pptxgen.cjs.js')

/** 1x1 transparent PNG */
const PNG = 'image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=='

/** Parses XML strictly (well-formedness, declared namespaces, allowed characters) into a small tree. */
function parseXml (xml, name) {
	const parser = new SaxesParser({ xmlns: true })
	const root = { name: '#root', attrs: {}, children: [], text: '' }
	const stack = [root]
	parser.on('error', err => { throw new Error(`${name}: ${err.message}`) })
	parser.on('opentag', tag => {
		const node = { name: tag.name, attrs: {}, children: [], text: '' }
		for (const [key, attr] of Object.entries(tag.attributes)) node.attrs[key] = attr.value
		stack.at(-1).children.push(node)
		stack.push(node)
	})
	parser.on('text', text => { stack.at(-1).text += text })
	parser.on('closetag', () => { stack.pop() })
	parser.write(xml).close()
	return root.children[0]
}

/** Every descendant with this (prefixed) name, in document order. */
function findAll (node, name) {
	const found = []
	for (const child of node.children) {
		if (child.name === name) found.push(child)
		found.push(...findAll(child, name))
	}
	return found
}

const find = (node, name) => findAll(node, name)[0]
const childNames = node => node.children.map(child => child.name)

/** Unzips a package and parses each of its XML parts. */
async function readPackage (buffer, label = '') {
	const zip = await JSZip.loadAsync(buffer)
	const parts = {}
	const xml = {}
	for (const entry of Object.values(zip.files)) {
		if (entry.dir) continue
		parts[entry.name] = await entry.async('nodebuffer')
		if (/\.(xml|rels)$/.test(entry.name)) xml[entry.name] = parseXml(parts[entry.name].toString('utf8'), label + entry.name)
	}
	return { zip, parts, xml, text: name => parts[name].toString('utf8') }
}

/** Package rules shared by .pptx and .xlsx files. Returns the list of broken ones. */
function packageProblems ({ parts, xml, text }) {
	const problems = []
	const types = xml['[Content_Types].xml']
	const defaults = new Map()
	const overrides = new Map()

	for (const node of types.children) {
		const [map, key] = node.name === 'Default' ? [defaults, node.attrs.Extension.toLowerCase()] : [overrides, node.attrs.PartName]
		if (map.has(key)) problems.push(`content type declared twice: ${key}`)
		map.set(key, node.attrs.ContentType)
	}
	for (const name of overrides.keys()) {
		if (!parts[name.slice(1)]) problems.push(`content type declared for a missing part: ${name}`)
	}
	for (const name of Object.keys(parts)) {
		if (name === '[Content_Types].xml') continue
		if (!overrides.has('/' + name) && !defaults.has(name.split('.').pop().toLowerCase())) problems.push(`part without a content type: ${name}`)
	}

	for (const [name, root] of Object.entries(xml)) {
		if (/="(NaN|undefined|null|Infinity|\[object Object\])"|>(NaN|undefined|\[object Object\])</.test(text(name))) problems.push(`${name}: invalid value (NaN, undefined...)`)
		if (!name.endsWith('.rels')) continue

		const base = path.posix.join(path.posix.dirname(name), '..')
		const owner = path.posix.join(base, path.posix.basename(name, '.rels'))
		const ids = new Set()
		for (const { attrs } of root.children) {
			if (ids.has(attrs.Id)) problems.push(`${name}: duplicate relationship ${attrs.Id}`)
			ids.add(attrs.Id)
			if (attrs.TargetMode === 'External') continue
			const target = attrs.Target.startsWith('/') ? attrs.Target.slice(1) : path.posix.join(base, attrs.Target)
			if (!parts[target]) problems.push(`${name}: ${attrs.Id} points to a missing part (${attrs.Target})`)
		}
		if (xml[owner]) {
			for (const [, id] of text(owner).matchAll(/ r:(?:id|embed|link|pict)="([^"]*)"/g)) {
				if (id && !ids.has(id)) problems.push(`${owner}: unknown relationship ${id}`)
			}
		}
	}
	return problems
}

/** Rules that are specific to presentations. */
function deckProblems (pkg) {
	const problems = packageProblems(pkg)
	for (const [name, root] of Object.entries(pkg.xml)) {
		if (/^ppt\/(slides|slideLayouts|slideMasters)\/[^/]+$/.test(name)) {
			const ids = findAll(root, 'p:cNvPr').map(node => node.attrs.id)
			const twice = ids.filter((id, idx) => ids.indexOf(id) !== idx)
			if (twice.length > 0) problems.push(`${name}: duplicate shape id ${[...new Set(twice)].join(', ')}`)
		}
		if (/^ppt\/charts\/[^/]+\.xml$/.test(name)) problems.push(...chartProblems(root).map(problem => `${name}: ${problem}`))
	}
	return problems
}

/** Unzips a generated file and fails when it (or a workbook embedded in it) is damaged. */
async function openDeck (buffer) {
	const pkg = await readPackage(buffer)
	const problems = deckProblems(pkg)
	pkg.workbooks = {}
	for (const name of Object.keys(pkg.parts).filter(part => part.endsWith('.xlsx'))) {
		pkg.workbooks[name] = await readPackage(pkg.parts[name], `${name} > `)
		problems.push(...packageProblems(pkg.workbooks[name]).map(problem => `${name} > ${problem}`))
	}
	assert.deepEqual(problems.slice(0, 20), [], 'the generated file is damaged')
	return pkg
}

/**
 * Builds a deck, checks it, and returns its parts.
 * @param {(pptx: PptxGenJS) => void} build fills the presentation
 */
async function makeDeck (build) {
	const pptx = new PptxGenJS()
	await build(pptx)
	return await openDeck(await pptx.write({ outputType: 'nodebuffer' }))
}

/** Same as `makeDeck()` for a single slide; returns the parsed slide as `slide`. */
async function makeSlide (build) {
	const deck = await makeDeck(async pptx => await build(pptx.addSlide(), pptx))
	return Object.assign(deck, { slide: deck.xml['ppt/slides/slide1.xml'] })
}

/** Cells of a workbook embedded in a presentation, ex: `{ A2: 'Jan', B2: 12 }`. */
function readCells (workbook) {
	const strings = findAll(workbook.xml['xl/sharedStrings.xml'], 'si').map(node => findAll(node, 't').map(({ text }) => text).join(''))
	const cells = {}
	for (const node of findAll(workbook.xml['xl/worksheets/sheet1.xml'], 'c')) {
		const text = find(node, 'v').text
		assert.notEqual(text, '', `${node.attrs.r} has an empty value`)
		if (node.attrs.t === 's') assert.ok(Number(text) < strings.length, `${node.attrs.r} points to a missing string`)
		cells[node.attrs.r] = node.attrs.t === 's' ? strings[Number(text)] : Number(text)
	}
	return cells
}

/** Name of the first part in a folder, ex: `partName(deck, 'ppt/charts/')`. */
const partName = (deck, prefix) => Object.keys(deck.parts).find(name => name.startsWith(prefix) && /\.(xml|xlsx)$/.test(name) && !name.includes('_rels'))

module.exports = { PNG, PptxGenJS, childNames, find, findAll, makeDeck, makeSlide, openDeck, parseXml, partName, readCells, readPackage }
