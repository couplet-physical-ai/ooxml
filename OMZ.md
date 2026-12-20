# Fork build of pptx-react-viewer 5.18.0

This branch holds the built package (`dist/`), made from branch `omz/pptx-5.18.0` of this repository, which is the
upstream tag `pptx-react-viewer@5.18.0` plus two commits:

- The collaboration follow bar (drawn `position: fixed` at the top of the page) stays out when the host passes
  `showToolbar={false}`, like the rest of the editor chrome; presence and broadcast follow keep running.
- When the deck shrinks under the current slide (a collaborator deletes it, or a shared undo removes it), the active
  slide moves to the last slide instead of pointing past the end, which left no active slide and blocked inserts.
- No remote cursor is drawn for a peer whose pointer has not been over the slide yet (presence starts at the origin,
  and touch screens never send a pointer move), instead of a phantom arrow in the slide's top-left corner.

Built with `bun run build` in `viewers/pptx/packages/react`, against the published `ooxml-core` 2.22.0 and
`ooxml-ui` 2.21.1. The type declarations and stylesheets are byte-identical to the 5.18.0 release; two JavaScript
chunks differ. Licence: Apache-2.0, unchanged (LICENSE, NOTICE).
