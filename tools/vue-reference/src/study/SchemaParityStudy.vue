<script setup lang="ts">
import { onMounted, ref } from "vue";
import { SchemaBuilder, type SchemaBuilderSchema } from "@arcships/vue-ui";

const state = new URLSearchParams(window.location.search).get("state") ?? "default";
const defaultSchema: SchemaBuilderSchema = {
  properties: [
    { id: "statement-period", name: "statement_period", type: "string", description: "Date range covered by the bank statement." },
    { id: "account-type", name: "account_type", type: "enum", description: "Account product shown on the statement.", enumValues: [
      { id: "account-type-checking", value: "checking", description: "Standard checking account." },
      { id: "account-type-savings", value: "savings", description: "Savings or money market account." },
    ] },
    { id: "account-holder", name: "account_holder", type: "object", description: "Person or business that owns the account.", properties: [
      { id: "holder-name", name: "name", type: "string", description: "Full account holder name." },
      { id: "holder-address", name: "address", type: "object", description: "Mailing address for the account holder.", properties: [
        { id: "holder-address-line-1", name: "line_1", type: "string", description: "Street address line." },
        { id: "holder-address-city", name: "city", type: "string", description: "City from the mailing address." },
      ] },
    ] },
    { id: "transactions", name: "transactions", type: "array", description: "Posted account activity during the statement period.", itemType: "object", properties: [
      { id: "transaction-date", name: "date", type: "string", description: "Posting date for the transaction." },
      { id: "transaction-description", name: "description", type: "string", description: "Statement transaction description." },
      { id: "transaction-amount", name: "amount", type: "number", description: "Signed transaction amount." },
    ] },
  ],
};
const schema = ref<SchemaBuilderSchema>(
  state === "empty"
    ? { properties: [] }
    : state === "validation"
      ? {
          properties: [
            { id: "v1", name: "", type: "string", description: "Missing key." },
            { id: "v2", name: "amount", type: "number", description: "First amount." },
            { id: "v3", name: "amount", type: "integer", description: "Duplicate amount." },
          ],
        }
      : structuredClone(defaultSchema),
);
onMounted(() => { document.documentElement.dataset.studyReady = "true"; });
</script>

<template>
  <main class="schema-study-surface" :data-study-state="state">
    <div class="schema-study-panel" data-study-stage>
      <SchemaBuilder
        :schema="schema"
        :read-only="state === 'read-only'"
        :loading="state === 'loading'"
        :error="state === 'error' ? 'Schema could not be loaded.' : undefined"
      />
    </div>
  </main>
</template>
