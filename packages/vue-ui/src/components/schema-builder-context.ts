// Shared row context for the Vue SchemaBuilder block (#299).
import type { InjectionKey } from "vue"
import type {
  SchemaBuilderEnumValue,
  SchemaBuilderField,
  SchemaBuilderFieldType,
} from "../types"
import type { SchemaBuilderIssue } from "../schema-builder"

export interface SchemaBuilderRowContext {
  readOnly: () => boolean
  issuesFor: (fieldId: string) => SchemaBuilderIssue[]
  updateField: (fieldId: string, patch: Partial<SchemaBuilderField>) => void
  removeField: (fieldId: string) => void
  moveField: (fieldId: string, delta: -1 | 1) => void
  addProperty: (parentId: string | null) => void
  typeLabel: (type: SchemaBuilderFieldType) => string
  typeLabelForArray: (field: SchemaBuilderField) => string
  /** Drag/pointer-keyboard reorder state shared with every nested table. */
  draggingId: () => string | null
  dropTargetId: () => string | null
  beginPointerDrag: (fieldId: string, event: PointerEvent) => void
  onDragKeydown: (fieldId: string, event: KeyboardEvent) => void
  reorderEnumValues: (
    fieldId: string,
    item: boolean,
    values: SchemaBuilderEnumValue[],
  ) => void
}

export const SCHEMA_BUILDER_CONTEXT: InjectionKey<SchemaBuilderRowContext> = Symbol(
  "arcships.schema-builder",
)
