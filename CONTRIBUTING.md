# Contributing

Thank you for your help! This is a maintained version of [PptxGenJS](https://github.com/gitbrent/PptxGenJS), not the official project. Its goals, in order:

1. Files that PowerPoint opens without repair
2. No breaking change for people who come from PptxGenJS 4.x
3. Few dependencies, none with a known vulnerability

New features are welcome when they are small. For a large one, please open an issue first.

## Report a problem

Open an [issue](https://github.com/TheFraTo/pptxgenjs-maintained/issues) with a few lines of code that show it, the version of the library, and the application that opens the file. Do not attach a presentation with private content.

For a security problem, use [a private report](https://github.com/TheFraTo/pptxgenjs-maintained/security/advisories/new) instead.

## Set up

You need Node.js 20 or later.

```bash
npm ci
npm test
```

| Command                | Use                                                                             |
| ---------------------- | ------------------------------------------------------------------------------- |
| `npm test`             | builds `src/bld/` and runs `tests/*.test.js`                                    |
| `npm run lint`         | checks the style                                                                |
| `npm run typecheck`    | checks the types                                                                |
| `npm run test:openxml` | validates the demos with Microsoft's Open XML SDK (needs the .NET SDK, 8 or later) |
| `npm run ship`         | builds `dist/` (for a release only)                                             |

## Make a change

- Write a test that fails without your change, and passes with it. `tests/helpers/deck.js` writes a presentation, unzips it, and checks what PowerPoint checks: valid XML, unique ids, relationships, content types, order of the elements of charts.
- Change the files of `src/`. Do not include `dist/` or `src/bld/`: they are built for each release.
- A new or changed option also goes in `src/core-interfaces.ts`, `types/index.d.ts` and, if it is visible, in `demos/modules/`.
- Values that come from the user go through `encodeXmlEntities()`, colors through `createColorElement()`.
- Never change the objects that the user gives: they can be used again.
- If your change comes from a pull request or an issue of the original project, name it and its author.

By contributing, you agree that your work is under the [MIT license](LICENSE) of the project.

## Fixes for the original project

A fix that also applies to PptxGenJS is worth [a pull request there](https://github.com/gitbrent/PptxGenJS/pulls). Please check that it is not already proposed.
