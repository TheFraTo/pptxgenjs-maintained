// Writes the decks that `npm run test:openxml` validates: every demo of `demos/modules`, one file per topic.
import { mkdirSync } from 'node:fs'
import { createRequire } from 'node:module'
import path from 'node:path'
import { fileURLToPath } from 'node:url'
import { execGenSlidesFuncs } from '../../demos/modules/demos.mjs'

const here = path.dirname(fileURLToPath(import.meta.url))
const PptxGenJS = createRequire(import.meta.url)('../../src/bld/pptxgen.cjs.js')
const decks = path.join(here, 'decks')
const { writeFile } = PptxGenJS.prototype

mkdirSync(decks, { recursive: true })
process.chdir(path.join(here, '../../demos/node')) // the demos use paths that are relative to this folder

for (const topic of ['Master', 'Chart', 'Image', 'Media', 'Shape', 'Text', 'Table']) {
	PptxGenJS.prototype.writeFile = function () {
		return writeFile.call(this, { fileName: path.join(decks, `${topic}.pptx`) })
	}
	await execGenSlidesFuncs(topic, PptxGenJS)
}
