'use strict'

// The published files (`dist/`, `types/`), loaded by name as an application does. Run `npm run ship` to refresh them.

const test = require('node:test')
const assert = require('node:assert/strict')
const fs = require('node:fs')
const path = require('node:path')
const { spawnSync } = require('node:child_process')

const root = path.join(__dirname, '..')
const { name } = require('../package.json')

const node = (...args) => {
	const { status, stdout, stderr } = spawnSync(process.execPath, args, { cwd: root, encoding: 'utf8' })
	return { status, output: (stdout + stderr).trim() }
}

test('import and require give the same class', () => {
	const script = `import { createRequire } from 'node:module'
		import PptxGenJS from '${name}'
		console.log(String(PptxGenJS === createRequire(${JSON.stringify(path.join(root, 'package.json'))})('${name}')), typeof new PptxGenJS().addSlide)`
	assert.equal(node('--input-type=module', '-e', script).output, 'true function')
})

for (const [file, options] of [
	['esm.mts', ['--module', 'nodenext']],
	['cjs.cts', ['--module', 'nodenext']],
	['app.ts', ['--module', 'esnext', '--moduleResolution', 'bundler']],
]) {
	test(`types: ${options.slice(1).join(' ')}, ${file}`, t => {
		const folder = fs.mkdtempSync(path.join(__dirname, 'types-'))
		t.after(() => fs.rmSync(folder, { recursive: true }))
		fs.writeFileSync(path.join(folder, file), `import PptxGenJS from '${name}'
			const options: PptxGenJS.TextPropsOptions = { x: 1, y: 1, w: 1, h: 1 }
			new PptxGenJS().addSlide().addText('Hi', options)`)
		const { status, output } = node('node_modules/typescript/bin/tsc', '--noEmit', '--strict', '--target', 'es2022', '--types', 'node', ...options, path.join(folder, file))
		assert.equal(output, '')
		assert.equal(status, 0)
	})
}
