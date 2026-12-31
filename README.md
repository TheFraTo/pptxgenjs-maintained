# pptxgenjs-maintained

**A maintained version of [PptxGenJS](https://github.com/gitbrent/PptxGenJS), the JavaScript library that creates PowerPoint presentations.**

> [!IMPORTANT]
> This is **not** the official project. PptxGenJS was created by [Brent Ely](https://github.com/gitbrent) and its many [contributors](#-contributors), and all the credit for the library goes to them.
> This version starts from PptxGenJS 4.0.1, keeps the same API, and focuses on fixes. If the original project publishes these fixes, use the original.

## Why this version?

- **Files that open.** The last release of PptxGenJS could write files that PowerPoint had to repair, or refused: some combo charts, table options, shadows, special characters in names, notes, etc. These are fixed, each with a test.
- **No known vulnerability.** `image-size` ([GHSA-5p2g-fcmc-qvqq](https://github.com/advisories/GHSA-5p2g-fcmc-qvqq), [GHSA-w3rx-r6r6-pgpr](https://github.com/advisories/GHSA-w3rx-r6r6-pgpr)) and `https` are gone: the only dependency is [JSZip](https://github.com/Stuk/jszip).
- **Automated tests.** Every change runs a test suite, and the demo presentations are checked with Microsoft's [Open XML SDK](https://github.com/dotnet/Open-XML-SDK).

The full list is in the [changelog](CHANGELOG.md).

## Moving from PptxGenJS

```bash
npm uninstall pptxgenjs
npm install pptxgenjs-maintained
```

```js
import pptxgen from "pptxgenjs-maintained";
```

Or keep your imports as they are, with an alias (this also works for a dependency of a dependency, with [`overrides`](https://docs.npmjs.com/cli/configuring-npm/package-json#overrides)):

```bash
npm install pptxgenjs@npm:pptxgenjs-maintained
```

The API is the one of PptxGenJS 4.0.1, so its [documentation](https://gitbrent.github.io/PptxGenJS/) applies. Before you switch, read "Changed" in the [changelog](CHANGELOG.md): a few mistakes that used to give a damaged file now throw an error.

## 🚀 Features

**PptxGenJS lets you generate professional PowerPoint presentations in JavaScript - directly from Node, React, Vite, Electron, or even the browser.**
The library outputs standards-compliant Open Office XML (OOXML) files compatible with:

- ✅ Microsoft PowerPoint
- ✅ Apple Keynote
- ✅ LibreOffice Impress
- ✅ Google Slides (via import)

Design custom slides, charts, images, tables, and templates programmatically - no PowerPoint install or license required.

### Works Everywhere

- Supports every major modern browser - desktop and mobile
- Seamlessly integrates with **Node.js**, **React**, **Angular**, **Vite**, and **Electron**
- Compatible with **PowerPoint**, **Keynote**, **LibreOffice**, and other OOXML apps

### Full-Featured

- Create all major slide objects: **text, tables, shapes, images, charts**, and more
- Define custom **Slide Masters** for consistent academic or corporate branding
- Supports **SVGs**, **animated GIFs**, **YouTube embeds**, **RTL text**, and **Asian fonts**

### Simple & Powerful

- Ridiculously easy to use - create a presentation in 4 lines of code
- Full **TypeScript definitions** for autocomplete and inline documentation
- Includes **75+ demo slides** covering every feature and usage pattern

### Export Your Way

- Instantly download `.pptx` files from the browser with proper MIME handling
- Export as **base64**, **Blob**, **Buffer**, or **Node stream**
- Supports compression and advanced output options for production use

### HTML to PowerPoint Magic

- Convert any HTML `<table>` to one or more slides with a single line of code → [Explore the HTML-to-PPTX feature](#html-to-powerpoint-magic)

## 🌐 Live Demos

Try PptxGenJS right in your browser - no setup required. These demos are hosted by the original project and run its version of the library.

- [Basic Slide Demo](https://gitbrent.github.io/PptxGenJS/demos/) - Build a basic presentation in seconds
- [Full Feature Showcase](https://gitbrent.github.io/PptxGenJS/demo/browser/index.html) - Explore every available feature

> Perfect for testing compatibility or learning by example - all demos run 100% in the browser.

## 📦 Installation

Choose your preferred method:

### Quick Install (Node-based)

```bash
npm install pptxgenjs-maintained
```

```bash
yarn add pptxgenjs-maintained
```

### CDN (Browser Usage)

Use the bundled or minified version via [jsDelivr](https://www.jsdelivr.com/package/npm/pptxgenjs-maintained):

```html
<script src="https://cdn.jsdelivr.net/npm/pptxgenjs-maintained/dist/pptxgen.bundle.js"></script>
```

> Includes the sole dependency (JSZip) in one file.

Or load JSZip yourself:

```html
<script src="https://cdn.jsdelivr.net/npm/jszip@3/dist/jszip.min.js"></script>
<script src="https://cdn.jsdelivr.net/npm/pptxgenjs-maintained/dist/pptxgen.min.js"></script>
```

## 🚀 Universal Compatibility

PptxGenJS works seamlessly in **modern web and Node environments**, thanks to dual ESM and CJS builds. Whether you're building a CLI tool, an Electron app, or a web-based presentation builder, the library adapts automatically to your stack.

### Supported Platforms

- **Node.js** – generate presentations in backend scripts, APIs, or CLI tools
- **React / Angular / Vite / Webpack** – just import and go, no config required
- **Electron** – build native apps with full filesystem access and PowerPoint output
- **Browser (Vanilla JS)** – embed in web apps with direct download support
- **Serverless / Edge Functions** – use in AWS Lambda, Vercel, Cloudflare Workers, etc.

> _Vite, Webpack, and modern bundlers automatically select the right build via the `exports` field in `package.json`._

### Builds Provided

- **CommonJS**: [`dist/pptxgen.cjs.js`](./dist/pptxgen.cjs.js)
- **ES Module**: [`dist/pptxgen.es.js`](./dist/pptxgen.es.js)

## 📖 Documentation

### Quick Start Guide

PptxGenJS PowerPoint presentations are created via JavaScript by following 4 basic steps:

#### Angular/React, ES6, TypeScript

```typescript
import pptxgen from "pptxgenjs-maintained";

// 1. Create a new Presentation
let pres = new pptxgen();

// 2. Add a Slide
let slide = pres.addSlide();

// 3. Add one or more objects (Tables, Shapes, Images, Text and Media) to the Slide
let textboxText = "Hello World from PptxGenJS!";
let textboxOpts = { x: 1, y: 1, color: "363636" };
slide.addText(textboxText, textboxOpts);

// 4. Save the Presentation
pres.writeFile();
```

#### Script/Web Browser

```javascript
// 1. Create a new Presentation
let pres = new PptxGenJS();

// 2. Add a Slide
let slide = pres.addSlide();

// 3. Add one or more objects (Tables, Shapes, Images, Text and Media) to the Slide
let textboxText = "Hello World from PptxGenJS!";
let textboxOpts = { x: 1, y: 1, color: "363636" };
slide.addText(textboxText, textboxOpts);

// 4. Save the Presentation
pres.writeFile();
```

That's really all there is to it!

## 💥 HTML-to-PowerPoint Magic

Convert any HTML `<table>` into fully formatted PowerPoint slides - automatically and effortlessly.

```javascript
let pptx = new pptxgen();
pptx.tableToSlides("tableElementId");
pptx.writeFile({ fileName: "html2pptx-demo.pptx" });
```

Perfect for transforming:

- Dynamic dashboards and data reports
- Exportable grids in web apps
- Tabular content from CMS or BI tools

[View Full Docs & Live Demo](https://gitbrent.github.io/PptxGenJS/html2pptx/)

## 📚 Full Documentation

Complete API reference, tutorials, and integration guides are available on the docs site of the original project: [https://gitbrent.github.io/PptxGenJS](https://gitbrent.github.io/PptxGenJS)

## 🛠️ Issues and contributions

Report problems of this version [here](https://github.com/TheFraTo/pptxgenjs-maintained/issues), not to the original project. The most useful report is a few lines of code that write a file PowerPoint does not open.

To contribute, see [CONTRIBUTING.md](CONTRIBUTING.md).

### Known limits

- `margin` of a text box: an array is read as `[left, right, bottom, top]`, while the type definitions say `[top, right, bottom, left]`. It is the behavior of PptxGenJS 4.0.1, and presentations depend on it, so it has not been changed.
- In Node.js, SVG images have no PNG version for the applications that cannot read SVG, such as PowerPoint 2013. In a browser, they have one.
- `path` of images and media is read as it is: a file of the server, or any address it can reach. Do not pass a `path` that comes from your users without checking it.

## 🙏 Contributors

PptxGenJS is the work of [Brent Ely](https://github.com/gitbrent) and of [everyone who contributed to it](https://github.com/gitbrent/PptxGenJS/graphs/contributors). ❤️

Several fixes of this version come from pull requests that were open on the original project. Their authors are named in the [changelog](CHANGELOG.md).

Special thanks of the original project:

- [Dzmitry Dulko](https://github.com/DzmitryDulko) - Getting the project published on NPM
- [Michal Kacerovský](https://github.com/kajda90) - New Master Slide Layouts and Chart expertise
- [Connor Bowman](https://github.com/conbow) - Adding Placeholders
- [Reima Frgos](https://github.com/ReimaFrgos) - Multiple chart and general functionality patches
- [Matt King](https://github.com/kyrrigle) - Chart expertise
- [Mike Wilcox](https://github.com/clubajax) - Chart expertise
- [Joonas](https://github.com/wyozi) - [react-pptx](https://github.com/wyozi/react-pptx)

PowerPoint shape definitions and some XML code via [Officegen Project](https://github.com/Ziv-Barber/officegen)

## 📜 License

[MIT](LICENSE), like the original.

Copyright &copy; 2015-present [Brent Ely](https://github.com/gitbrent/)
