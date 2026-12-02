import type { SchemaBuilderSchema } from "@arcships/vue-ui"

/**
 * Reference sample schema for `/schema-builder` in bare mode (#348).
 *
 * Mirrors `SAMPLE_SCHEMA` in the pinned reference
 * (`tools/extend-reference/src/upstream/components/extend/schema-builder.tsx`):
 * a bank-statement schema with a scalar, an enum, a nested object (with its own
 * nested address) and an array of objects.
 */
export const SCHEMA_BUILDER_REFERENCE_FIXTURE: SchemaBuilderSchema = {
  properties: [
    {
      id: "statement-period",
      name: "statement_period",
      type: "string",
      required: false,
      description: "Date range covered by the bank statement.",
    },
    {
      id: "account-type",
      name: "account_type",
      type: "enum",
      required: false,
      description: "Account product shown on the statement.",
      enumValues: [
        { id: "account-type-checking", value: "checking", description: "Standard checking account." },
        { id: "account-type-savings", value: "savings", description: "Savings or money market account." },
      ],
    },
    {
      id: "account-holder",
      name: "account_holder",
      type: "object",
      required: false,
      description: "Person or business that owns the account.",
      properties: [
        {
          id: "holder-name",
          name: "name",
          type: "string",
          required: false,
          description: "Full account holder name.",
        },
        {
          id: "holder-address",
          name: "address",
          type: "object",
          required: false,
          description: "Mailing address for the account holder.",
          properties: [
            {
              id: "holder-address-line-1",
              name: "line_1",
              type: "string",
              required: false,
              description: "Street address line.",
            },
            {
              id: "holder-address-city",
              name: "city",
              type: "string",
              required: false,
              description: "City from the mailing address.",
            },
          ],
        },
      ],
    },
    {
      id: "transactions",
      name: "transactions",
      type: "array",
      required: false,
      description: "Posted account activity during the statement period.",
      itemType: "object",
      properties: [
        { id: "transaction-date", name: "date", type: "string", required: false, description: "Posting date for the transaction." },
        { id: "transaction-description", name: "description", type: "string", required: false, description: "Statement transaction description." },
        { id: "transaction-amount", name: "amount", type: "number", required: false, description: "Signed transaction amount." },
      ],
    },
  ],
}
