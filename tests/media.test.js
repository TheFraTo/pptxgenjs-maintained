'use strict'

const test = require('node:test')
const assert = require('node:assert/strict')
const fs = require('node:fs')
const http = require('node:http')
const path = require('node:path')
const { PNG, findAll, makeSlide } = require('./helpers/deck.js')

const pos = { x: 1, y: 1, w: 1, h: 1 }
const FILE = path.join(__dirname, 'fixtures', 'pixel.png')
const BYTES = fs.readFileSync(FILE)
const SVG = '<svg xmlns="http://www.w3.org/2000/svg" width="10" height="10"><rect width="10" height="10"/></svg>'

const media = deck => Object.entries(deck.parts).filter(([name]) => name.startsWith('ppt/media/'))

/** Serves `/image.png`, `/image.svg`, `/moved` (to the image), `/loop` and nothing else. Closed at the end of the test. */
async function serve (t) {
	const requests = []
	const server = http.createServer((req, res) => {
		requests.push(req.url)
		if (req.url === '/image.png') res.end(BYTES)
		else if (req.url === '/image.svg') res.end(SVG)
		else if (req.url === '/moved') res.writeHead(302, { Location: 'image.png' }).end()
		else if (req.url === '/loop') res.writeHead(302, { Location: '/loop' }).end()
		else res.writeHead(404).end('<html>Not found</html>')
	})
	await new Promise(resolve => server.listen(0, '127.0.0.1', resolve))
	t.after(() => { server.closeAllConnections(); server.close() })
	return { requests, url: `http://127.0.0.1:${server.address().port}` }
}

test('an image comes from a file, a URL, or a URL that redirects', async t => {
	const { url } = await serve(t)
	for (const image of [FILE, `${url}/image.png`, `${url}/moved`]) {
		const deck = await makeSlide(slide => { slide.addImage({ ...pos, path: image }) })
		assert.deepEqual(media(deck).map(([, data]) => data.equals(BYTES)), [true], image)
	}
})

test('an image used several times is loaded and stored once', async t => {
	const { requests, url } = await serve(t)
	const deck = await makeSlide(slide => { for (let idx = 0; idx < 3; idx++) slide.addImage({ ...pos, path: `${url}/image.png` }) })
	assert.equal(requests.length, 1)
	assert.equal(media(deck).length, 1)
	assert.equal(findAll(deck.slide, 'p:pic').length, 3)
})

test('media that cannot be loaded make the export fail, with their address', async t => {
	const { url } = await serve(t)
	for (const image of ['missing.png', `${url}/missing.png`, `${url}/loop`, 'http://127.0.0.1:1/image.png', 'https://127.0.0.1:1/image.png']) {
		await assert.rejects(makeSlide(slide => { slide.addImage({ ...pos, path: image }) }), err => err.message.includes(image), image)
	}
})

// LibreOffice shows the preview: a "broken image" picture there would hide the SVG
test('in Node, the preview of an SVG is the SVG itself', async t => {
	const { url } = await serve(t)
	const data = `image/svg+xml;base64,${Buffer.from(SVG).toString('base64')}`
	for (const image of [{ path: `${url}/image.svg` }, { data }]) {
		const files = media(await makeSlide(slide => { slide.addImage({ ...pos, ...image }) }))
		assert.deepEqual(files.map(([name]) => path.extname(name)), ['.png', '.svg'])
		assert.deepEqual(files.map(([, content]) => content.toString()), [SVG, SVG])
	}
})

test('base64 data can have any of the usual prefixes', async () => {
	const base64 = PNG.split(',')[1]
	const deck = await makeSlide(slide => { for (const prefix of ['image/png;base64,', 'data:image/png;base64,']) slide.addImage({ ...pos, data: prefix + base64 }) })
	assert.deepEqual(media(deck).map(([, data]) => data.toString('base64') === base64), [true, true])
})

test('a redirect to an invalid address makes the export fail, not the process', async t => {
	const server = http.createServer((req, res) => { res.writeHead(302, { Location: 'http://[' }).end() })
	await new Promise(resolve => server.listen(0, '127.0.0.1', resolve))
	t.after(() => { server.closeAllConnections(); server.close() })
	const image = `http://127.0.0.1:${server.address().port}/image.png`
	await assert.rejects(makeSlide(slide => { slide.addImage({ ...pos, path: image }) }), err => err.message.includes(image))
})

test('audio and video types that start with x- keep their own content type', async () => {
	const deck = await makeSlide(slide => {
		slide.addMedia({ ...pos, type: 'audio', data: 'audio/x-wav;base64,AAAA' })
		slide.addMedia({ ...pos, type: 'video', data: 'video/x-msvideo;base64,AAAA' })
	})
	const types = Object.fromEntries(findAll(deck.xml['[Content_Types].xml'], 'Default').map(({ attrs }) => [attrs.Extension, attrs.ContentType]))
	assert.equal(types['x-wav'], 'audio/x-wav')
	assert.equal(types['x-msvideo'], 'video/x-msvideo')
})
