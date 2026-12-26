import type { DocModel, OoxmlPackage } from "@arcships/docx-core"

export interface DocxControllerAgentHooks {
  /**
   * Replace the editor's active `DocModel` without pushing a duplicate entry
   * onto the editor's internal undo stack (the agent session coordinates undo).
   */
  replaceModel: (nextModel: DocModel) => boolean
  /** Return the currently loaded OOXML base package, if any. */
  getBasePackage: () => OoxmlPackage | undefined
}

const docxAgentHooksRegistry = new WeakMap<object, DocxControllerAgentHooks>()

export function registerDocxControllerAgentHooks(
  controller: object,
  hooks: DocxControllerAgentHooks,
): void {
  docxAgentHooksRegistry.set(controller, hooks)
}

export function getDocxControllerAgentHooks(
  controller: object | null | undefined,
): DocxControllerAgentHooks | null {
  if (!controller || typeof controller !== "object") {
    return null
  }
  return docxAgentHooksRegistry.get(controller) ?? null
}
