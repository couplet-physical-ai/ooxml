# Fork build of ooxml-ui 2.21.1

This branch holds the built package, made from branch `omz/xlsx-ui-2.21.1` of this repository
(`9b4c9df0fa33672f55a1d784c8bf0b6c84bf05b7`), which is the upstream tag `ooxml-ui@2.21.1` plus one commit:

- `<xlsx-editor>` gains `runCommand(id, arg)`, `commandState(id)` and `addSheet()`, so a host that hides
  the ribbon can drive merge, rows and columns, freeze and sheet commands through the public element.
- A collaborator's name tag sits over the cell above their selection; it now fades once the selection has
  stayed put for 2.5 s and shows again when it moves. The outline stays.
- Toasts carry `part="toast toast-<kind>"`, so a host can restyle them with `::part()`.

Built with `bun run build` in `src/ui` against the published `ooxml-core` 2.22.0. Only `dist/xlsx.js` and
the declarations of the changed modules (`dist/xlsx/element-api.d.ts`, `dist/xlsx/index.d.ts`,
`dist/xlsx/grid/remote-layer.d.ts`, `dist/xlsx/grid/styles.d.ts`) differ from the 2.21.1 release; every
other file is the release's. Licence: Apache-2.0, unchanged (LICENSE, NOTICE).
