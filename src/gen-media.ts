/**
 * PptxGenJS: Media Methods
 */

import { IMG_BROKEN } from './core-enums'
import { PresSlide, SlideLayout, ISlideRelMedia } from './core-interfaces'

/** Real Node runtime (not a bundler's shim) */
const isNode = typeof process !== 'undefined' && !!process.versions?.node && process.release?.name === 'node'

const MAX_REDIRECTS = 5

/**
 * Download a file (Node)
 * @param {string} url - HTTP(S) address
 * @param {number} redirects - number of redirects that can still be followed
 * @return {Promise<Buffer>} content
 */
async function download(url: string, redirects = MAX_REDIRECTS): Promise<Buffer> {
	const { default: client } = url.toLowerCase().startsWith('https:') ? await import('node:https') : await import('node:http')

	return await new Promise<Buffer>((resolve, reject) => {
		client.get(url, res => {
			const { statusCode, headers } = res
			if (statusCode >= 300 && statusCode < 400 && headers.location) {
				res.resume() // (the content is not used)
				try {
					if (redirects < 1) throw new Error('too many redirects')
					resolve(download(new URL(headers.location, url).href, redirects - 1))
				} catch (ex) {
					reject(ex) // NOTE: an exception that is not caught here (ex: invalid address) stops the whole process
				}
				return
			}
			if (statusCode < 200 || statusCode >= 300) {
				res.resume()
				reject(new Error(`HTTP status ${statusCode}`))
				return
			}
			const chunks: Buffer[] = []
			res.on('data', (chunk: Buffer) => chunks.push(chunk))
			res.on('end', () => resolve(Buffer.concat(chunks)))
			res.on('error', reject)
		}).on('error', reject) // NOTE: without this one, an address that does not answer stops the whole process
	})
}

/**
 * Read a file or an URL (Node)
 * @param {string} path - path or URL
 * @return {Promise<string>} base64
 */
async function readNodeMedia(path: string): Promise<string> {
	if (/^https?:/i.test(path)) return (await download(path)).toString('base64')
	const { default: fs } = await import('node:fs')
	return fs.readFileSync(path).toString('base64')
}

/**
 * Read an URL (browser)
 * @param {string} path - URL
 * @return {Promise<string>} data URL
 */
async function readBrowserMedia(path: string): Promise<string> {
	return await new Promise<string>((resolve, reject) => {
		const xhr = new XMLHttpRequest()
		xhr.onload = () => {
			if (xhr.status >= 400) {
				reject(new Error(`HTTP status ${xhr.status}`))
				return
			}
			const reader = new FileReader()
			reader.onloadend = () => resolve(reader.result as string)
			reader.readAsDataURL(xhr.response)
		}
		xhr.onerror = () => reject(new Error('xhr.onerror'))
		xhr.open('GET', path)
		xhr.responseType = 'blob'
		xhr.send()
	})
}

/**
 * Encode Image/Audio/Video into base64
 * @param {PresSlide | SlideLayout} layout - slide layout
 * @return {Promise} promise
 */
export function encodeSlideMediaRels(layout: PresSlide | SlideLayout): Array<Promise<string>> {
	// PERF: Same `path` = same media: load it once
	const relsByPath = new Map<string, ISlideRelMedia[]>()
	const previewRels: ISlideRelMedia[] = []

	layout._relsMedia.forEach(rel => {
		if (rel.type === 'online') return
		// "SVG:" base64 data still requires a png to be generated (`isSvgPng` flag this as the preview image, not the SVG itself)
		if (rel.data) {
			if (rel.isSvgPng) previewRels.push(rel)
		} else if (!rel.path?.includes('preencoded')) {
			relsByPath.set(rel.path, [...(relsByPath.get(rel.path) || []), rel])
		}
	})

	const loadProms = Array.from(relsByPath).map(async ([path, rels]) => {
		let data = IMG_BROKEN
		try {
			data = isNode ? await readNodeMedia(path) : await readBrowserMedia(path)
		} catch (ex) {
			throw new Error(`ERROR: Unable to load media: "${path}"\n${String(ex)}`)
		} finally {
			rels.forEach(rel => (rel.data = data))
		}
		await Promise.all(rels.filter(rel => rel.isSvgPng).map(createSvgPngPreview))
		return 'done'
	})

	return [...loadProms, ...previewRels.map(createSvgPngPreview)]
}

/**
 * Create SVG preview image
 * @param {ISlideRelMedia} rel - slide rel
 * @return {Promise} promise
 */
async function createSvgPngPreview(rel: ISlideRelMedia): Promise<string> {
	// NOTE: Node cannot draw an SVG (https://github.com/gitbrent/PptxGenJS/issues/401), so the preview is the SVG itself:
	// PowerPoint does not use it (it shows the SVG image), and LibreOffice, which does, recognizes its content
	if (isNode) return 'done'
	return await new Promise((resolve, reject) => {
		// A: Create
		const image = new Image()

		// B: Set onload event
		image.onload = () => {
			// First: Check for any errors: This is the best method (try/catch wont work, etc.)
			if (image.width + image.height === 0) {
				image.onerror('h/w=0')
			}
			let canvas: HTMLCanvasElement = document.createElement('CANVAS') as HTMLCanvasElement
			const ctx = canvas.getContext('2d')
			canvas.width = image.width
			canvas.height = image.height
			ctx.drawImage(image, 0, 0)
			// Users running on local machine will get the following error:
			// "SecurityError: Failed to execute 'toDataURL' on 'HTMLCanvasElement': Tainted canvases may not be exported."
			// when the canvas.toDataURL call executes below.
			try {
				rel.data = canvas.toDataURL(rel.type)
				resolve('done')
			} catch (ex) {
				image.onerror(ex.toString())
			}
			canvas = null
		}
		image.onerror = () => {
			rel.data = IMG_BROKEN
			reject(new Error(`ERROR! Unable to load image (image.onerror): ${rel.path}`))
		}

		// C: Load image
		// NOTE: `data` can come without `data:` (ex: "image/svg+xml;base64,..."), which the browser would read as a path
		const data = typeof rel.data === 'string' ? rel.data : IMG_BROKEN
		image.src = data.startsWith('data:') ? data : `data:${data}`
	})
}

/**
 * FIXME: TODO: currently unused
 * TODO: Should return a Promise
 */
/*
function getSizeFromImage (inImgUrl: string): { width: number, height: number } {
	const sizeOf = typeof require !== 'undefined' ? require('sizeof') : null // NodeJS

	if (sizeOf) {
		try {
			const dimensions = sizeOf(inImgUrl)
			return { width: dimensions.width, height: dimensions.height }
		} catch (ex) {
			console.error('ERROR: sizeOf: Unable to load image: ' + inImgUrl)
			return { width: 0, height: 0 }
		}
	} else if (Image && typeof Image === 'function') {
		// A: Create
		const image = new Image()

		// B: Set onload event
		image.onload = () => {
			// FIRST: Check for any errors: This is the best method (try/catch wont work, etc.)
			if (image.width + image.height === 0) {
				return { width: 0, height: 0 }
			}
			const obj = { width: image.width, height: image.height }
			return obj
		}
		image.onerror = () => {
			console.error(`ERROR: image.onload: Unable to load image: ${inImgUrl}`)
		}

		// C: Load image
		image.src = inImgUrl
	}
}
*/
