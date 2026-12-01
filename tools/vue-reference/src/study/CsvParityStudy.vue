<script setup lang="ts">
import { onMounted, ref } from "vue";
import { CsvViewer } from "@arcships/vue-ui";

const params = new URLSearchParams(window.location.search);
const doc = params.get("doc") ?? "csv-viewer.csv";
const state = params.get("state") ?? "default";
const data = ref<string | null>(null);
const fetchError = state === "fetch-error";
onMounted(async () => {
  if (fetchError) {
    document.documentElement.dataset.studyReady = "true";
    return;
  }
  try {
    const response = await fetch(`/samples/${doc}`);
    data.value = await response.text();
    document.documentElement.dataset.studyReady = "true";
  } catch {
    document.documentElement.dataset.studyError = "fetch";
  }
});
</script>

<template>
  <main class="csv-study-surface" :data-study-state="state">
    <section class="csv-study-stage" data-study-stage>
      <div class="csv-study-viewer">
        <CsvViewer
          v-if="fetchError"
          src="/samples/csv-does-not-exist.csv"
          search
          class="h-full"
        />
        <div v-else-if="data === null" class="csv-study-loading">Loading</div>
        <CsvViewer
          v-else
          :data="data"
          :loading="state === 'loading'"
          search
          class="h-full"
        />
      </div>
    </section>
  </main>
</template>
