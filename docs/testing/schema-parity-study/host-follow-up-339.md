# SchemaBuilder host-only follow-up (#339)

This note records work intentionally **not** included in `fix/339`.

## Scope

The current `/schema-builder` demo page composes the product block with:

- the demo app navigation and page heading
- theme/read-only/import/reset controls
- a right-hand Events panel
- a fixed page layout around the block

The pinned reference `route.html?route=schema-builder` renders the SchemaBuilder
panel alone in a single stage. Removing or conditionally hiding the demo host
chrome is therefore a **host composition** change, not a SchemaBuilder block
change.

## Not done in this PR

- No removal of the Events panel.
- No removal of the demo navigation/header.
- No route mode or bare-block harness for `/schema-builder`.
- No attempt to make the demo page a pixel-aligned reference stage.

## Follow-up acceptance

A host-only follow-up should decide one of:

1. add an explicit bare/embedded demo mode that hides the host chrome and Events
   panel for reference parity; or
2. declare the host chrome permanent and exclude `/schema-builder` page-shell
   layout from the block parity gate.

Either choice must leave the `SchemaBuilder` component contract and its state
handling unchanged.
