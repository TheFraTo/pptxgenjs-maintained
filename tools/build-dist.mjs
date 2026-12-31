/**
 * Builds the files published in `dist/` from `src/`.
 * - pptxgen.cjs.js / pptxgen.es.js: CommonJS and ES modules (JSZip is a dependency)
 * - pptxgen.min.js: browser script (expects a global `JSZip`)
 * - pptxgen.bundle.js: browser script with JSZip included (also copied to the browser demo)
 * - types/index.d.mts: same as `index.d.ts`, for ES modules (TypeScript reads a `.d.ts` file of this package as CommonJS)
 *
 * USAGE: `npm run ship`
 */
import { execFileSync } from 'node:child_process'
import { copyFileSync, readFileSync, writeFileSync } from 'node:fs'
import { fileURLToPath } from 'node:url'
import { minify } from 'terser'

process.chdir(fileURLToPath(new URL('..', import.meta.url)))

const { version } = JSON.parse(readFileSync('package.json', 'utf8'))
const banner = `/* PptxGenJS ${version} */\n`

execFileSync(process.execPath, ['node_modules/rollup/dist/bin/rollup', '-c', '--bundleConfigAsCjs'], { stdio: 'inherit' })

for (const name of ['pptxgen.cjs.js', 'pptxgen.es.js']) {
	writeFileSync(`dist/${name}`, banner + readFileSync(`src/bld/${name}`, 'utf8'))
}

async function writeScript(name, sources) {
	const input = Object.fromEntries(sources.map(file => [file, readFileSync(file, 'utf8')]))
	const { code, map } = await minify(input, {
		format: { preamble: banner.trim() },
		sourceMap: { filename: name, url: `${name}.map` },
	})
	writeFileSync(`dist/${name}`, code + '\n')
	writeFileSync(`dist/${name}.map`, map)
}

await writeScript('pptxgen.min.js', ['src/bld/pptxgen.js'])
await writeScript('pptxgen.bundle.js', ['libs/jszip.min.js', 'libs/polyfill.min.js', 'src/bld/pptxgen.js'])

for (const name of ['pptxgen.bundle.js', 'pptxgen.bundle.js.map']) copyFileSync(`dist/${name}`, `demos/browser/js/${name}`)
copyFileSync('types/index.d.ts', 'types/index.d.mts')

console.log(`dist/ built (version ${version})`)
