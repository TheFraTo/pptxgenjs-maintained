'use strict'

const test = require('node:test')
const assert = require('node:assert/strict')
const fs = require('node:fs')
const path = require('node:path')
const { PNG, PptxGenJS, find, findAll, makeDeck, makeSlide, openDeck } = require('./helpers/deck.js')

const contentType = (deck, name) => {
	const types = deck.xml['[Content_Types].xml'].children
	const node = types.find(type => type.attrs.PartName === '/' + name) || types.find(type => type.attrs.Extension === name.split('.').pop())
	return node?.attrs.ContentType
}

test('content types list the one slide master, not one per slide', async () => {
	const deck = await makeDeck(pptx => { pptx.addSlide(); pptx.addSlide(); pptx.addSlide() })
	const masters = deck.xml['[Content_Types].xml'].children.filter(node => node.attrs.PartName?.includes('/slideMasters/'))
	assert.deepEqual(masters.map(node => node.attrs.PartName), ['/ppt/slideMasters/slideMaster1.xml'])
})

test('the notes master has its own theme', async () => {
	const deck = await makeDeck(pptx => { pptx.addSlide() })
	const themeOf = rels => deck.xml[rels].children.find(node => node.attrs.Type.endsWith('/theme')).attrs.Target
	assert.notEqual(themeOf('ppt/notesMasters/_rels/notesMaster1.xml.rels'), themeOf('ppt/slideMasters/_rels/slideMaster1.xml.rels'))
	assert.equal(contentType(deck, 'ppt/theme/theme2.xml'), 'application/vnd.openxmlformats-officedocument.theme+xml')
})

test('jpg images are declared as image/jpeg', async () => {
	const deck = await makeSlide(slide => { slide.addImage({ data: PNG.replace('png', 'jpg'), x: 1, y: 1, w: 1, h: 1 }) })
	const name = Object.keys(deck.parts).find(part => part.startsWith('ppt/media/'))
	assert.equal(contentType(deck, name), 'image/jpeg')
})

test('media that is only used in a master gets a content type', async () => {
	await makeDeck(pptx => {
		pptx.defineSlideMaster({ title: 'M', background: { color: 'FFFFFF' }, objects: [{ image: { data: PNG.replace('png', 'tiff'), x: 1, y: 1, w: 1, h: 1 } }] })
		pptx.addSlide({ masterName: 'M' })
	})
})

test('two extensions with the same content type are both declared', async () => {
	await makeSlide(slide => {
		slide.addMedia({ type: 'audio', data: 'audio/mp3;base64,AAAA', x: 1, y: 1, w: 1, h: 1 })
		slide.addMedia({ type: 'audio', data: 'audio/mp3;base64,AAAA', extn: 'm4a', x: 3, y: 1, w: 1, h: 1 })
		slide.addMedia({ type: 'audio', data: 'audio/wav;base64,AAAA', x: 5, y: 1, w: 1, h: 1 })
	})
})

test('an image path without a usable extension does not leak into the package', async () => {
	const deck = await makeSlide(slide => {
		slide.addImage({ path: path.join(__dirname, 'fixtures/pixel.png'), x: 1, y: 1, w: 1, h: 1 })
		slide._relsMedia[0].path = 'preencoded.png' // no network in tests: only the names matter
		slide._relsMedia[0].data = PNG
		slide.addImage({ path: 'https://example.com/photo/300&w=1', data: PNG.replace('image/png', 'image/x-unknown'), x: 2, y: 1, w: 1, h: 1 })
	})
	const names = Object.keys(deck.parts).filter(part => part.startsWith('ppt/media/'))
	assert.deepEqual(names, ['ppt/media/image-1-1.png', 'ppt/media/image-1-2.png'])
})

test('a master title with special characters gives valid part names', async () => {
	const deck = await makeDeck(pptx => {
		pptx.defineSlideMaster({ title: 'R&D <2026> / "Q1"', background: { data: PNG } })
		pptx.defineSlideMaster({ title: 'R&D <2026> \\ "Q1"', background: { data: PNG } })
		pptx.addSlide({ masterName: 'R&D <2026> / "Q1"' })
	})
	const names = Object.keys(deck.parts).filter(part => part.startsWith('ppt/media/'))
	assert.equal(names.length, 2)
	for (const name of names) assert.match(name, /^ppt\/media\/[\w-]+\.png$/)
	assert.equal(deck.xml['ppt/slideLayouts/slideLayout2.xml'].children[0].attrs.name, 'R&D <2026> / "Q1"')
})

test('master media does not overwrite the media of slide 1001 and up', async () => {
	const deck = await makeDeck(pptx => {
		pptx.defineSlideMaster({ title: 'M', objects: [{ image: { data: PNG, x: 1, y: 1, w: 1, h: 1 } }] })
		for (let idx = 0; idx < 1003; idx++) pptx.addSlide().addImage({ data: PNG, x: 1, y: 1, w: 1, h: 1 })
	})
	assert.equal(Object.keys(deck.parts).filter(part => part.startsWith('ppt/media/')).length, 1004)
})

test('the same video can be used twice on a slide', async () => {
	const deck = await makeSlide(slide => {
		slide.addMedia({ type: 'online', link: 'https://www.youtube.com/embed/x?a=1&b=2', x: 1, y: 1, w: 2, h: 2 })
		slide.addMedia({ type: 'online', link: 'https://www.youtube.com/embed/x?a=1&b=2', x: 4, y: 1, w: 2, h: 2 })
	})
	const videos = deck.xml['ppt/slides/_rels/slide1.xml.rels'].children.filter(rel => rel.attrs.Type.endsWith('/video'))
	assert.deepEqual(videos.map(rel => [rel.attrs.TargetMode, rel.attrs.Target]), Array(2).fill(['External', 'https://www.youtube.com/embed/x?a=1&b=2']))
})

test('the same media file can be used twice on a slide', async () => {
	const deck = await makeSlide(slide => {
		const file = path.join(__dirname, 'fixtures/pixel.png') // content is irrelevant
		slide.addMedia({ type: 'video', path: file, extn: 'mp4', x: 1, y: 1, w: 2, h: 2 })
		slide.addMedia({ type: 'video', path: file, extn: 'mp4', x: 4, y: 1, w: 2, h: 2 })
	})
	const rels = Object.fromEntries(deck.xml['ppt/slides/_rels/slide1.xml.rels'].children.map(rel => [rel.attrs.Id, rel.attrs.Type.split('/').pop()]))
	assert.deepEqual(findAll(deck.slide, 'a:videoFile').map(node => rels[node.attrs['r:link']]), ['video', 'video'])
	assert.deepEqual(findAll(deck.slide, 'p14:media').map(node => rels[node.attrs['r:embed']]), ['media', 'media'])
})

test('shape ids are unique on a slide', async () => {
	const deck = await makeDeck(pptx => {
		pptx.addSlide()
		const slide = pptx.addSlide()
		slide.slideNumber = { x: 1, y: 5 }
		for (let idx = 0; idx < 30; idx++) slide.addText(`Text ${idx}`, { x: 1, y: 1, w: 1, h: 1 })
		slide.addTable([['a']], { x: 1, y: 1, w: 1 })
		slide.addTable([['b']], { x: 1, y: 1, w: 1 })
		slide.addMedia({ type: 'online', link: 'https://example.com/v', x: 1, y: 1, w: 1, h: 1 })
		slide.addChart(pptx.ChartType.bar, [{ name: 'S', labels: ['a'], values: [1] }], { x: 1, y: 1, w: 1, h: 1 })
	})
	assert.equal(findAll(deck.xml['ppt/slides/slide2.xml'], 'p:cNvPr').length, 36)
})

test('a color background is complete', async () => {
	const deck = await makeSlide(slide => { slide.background = { color: 'FF0000' } })
	assert.deepEqual(find(deck.slide, 'p:bgPr').children.map(node => node.name), ['a:solidFill', 'a:effectLst'])
})

test('auto-paged slides stay in the section of the table', async () => {
	const deck = await makeDeck(pptx => {
		pptx.addSection({ title: 'First' })
		pptx.addSection({ title: 'Second' })
		const slide = pptx.addSlide({ sectionTitle: 'First' })
		pptx.addSlide({ sectionTitle: 'Second' })
		pptx.addSlide({ sectionTitle: 'Second' })
		slide.addTable(Array.from({ length: 120 }, (_, idx) => [`Row ${idx}`]), { x: 1, y: 1, w: 5, autoPage: true })
	})
	const sections = findAll(deck.xml['ppt/presentation.xml'], 'p14:section')
	const listed = sections.flatMap(node => findAll(node, 'p14:sldId').map(id => id.attrs.id))
	const slides = findAll(deck.xml['ppt/presentation.xml'], 'p:sldId').map(id => id.attrs.id)
	assert.deepEqual(sections.map(node => node.attrs.name), ['First', 'Second'])
	assert.equal(findAll(sections[1], 'p14:sldId').length, 2)
	assert.deepEqual([...listed].sort(), [...slides].sort())
})

test('section ids are uppercase GUIDs', async () => {
	const deck = await makeDeck(pptx => {
		for (let idx = 0; idx < 10; idx++) pptx.addSection({ title: `S${idx}` })
		pptx.addSlide({ sectionTitle: 'S0' })
	})
	for (const node of findAll(deck.xml['ppt/presentation.xml'], 'p14:section')) assert.match(node.attrs.id, /^\{[0-9A-F]{8}(-[0-9A-F]{4}){3}-[0-9A-F]{12}\}$/)
})

test('write() compresses when asked to', async () => {
	const pptx = new PptxGenJS()
	pptx.addSlide().addText('x'.repeat(1000), { x: 1, y: 1, w: 1, h: 1 })
	const stored = await pptx.write({ outputType: 'nodebuffer' })
	const deflated = await pptx.write({ outputType: 'nodebuffer', compression: true })
	assert.ok(deflated.length < stored.length / 2, `${deflated.length} vs ${stored.length}`)
})

test('writeFile() works without arguments', async t => {
	const folder = fs.mkdtempSync(path.join(__dirname, 'tmp-'))
	const cwd = process.cwd()
	t.after(() => { process.chdir(cwd); fs.rmSync(folder, { recursive: true }) })
	process.chdir(folder)
	const pptx = new PptxGenJS()
	pptx.addSlide()
	assert.equal(await pptx.writeFile(), 'Presentation.pptx')
	await openDeck(fs.readFileSync('Presentation.pptx'))
})
