<script setup lang="ts">
import { computed, ref } from "vue"
import { useRoute } from "vue-router"
import { isBareBlockRoute } from "../lib/host-layout"
import { CsvViewer, OfficeThemeProvider, type OfficeTheme } from "@arcships/vue-ui"
import DemoStageShell from "../site/components/DemoStageShell.vue"

const route = useRoute()
const bare = computed(() => isBareBlockRoute(route.path, route.query))
const theme = ref<OfficeTheme>("light")
const locale = ref<"en" | "zh-CN">("en")
const height = ref(560)
const status = ref("Choose a sample or upload a CSV file.")

const sampleText = [
  "Opportunity,Account,Amount,Stage,Owner,Notes",
  '"Enterprise renewal","Acme, Inc.",48000,Closing,Ada Lovelace,"Follow-up in Q1; legal review pending."',
  '"Data platform","上海远航",36000,Discovery,Grace Hopper,Initial call complete',
  '"Pilot expansion","Globex ""International""",12000,Proposal,Alan Turing,Needs security review',
  '"Support retainer",Initech,9000,Won,Ada Lovelace,',
  '"Regional rollout",Umbrella Health,27500,Negotiation,Katherine Johnson,Procurement wants a discount',
  '"Analytics add-on",Hooli,7200,Discovery,Grace Hopper,Budget confirmed',
  '"Mobile pilot",Vandelay Industries,5100,Closing,Ada Lovelace,Legal approved',
].join("\n")

const brokenText = 'Name,Team\n"unclosed,Alpha'

const stats = computed(() => {
  const rows = sampleText.trim().split("\n").length - 1
  return `${rows} sample rows · ${sampleText.length} characters`
})

function onLoad(event: { fileName: string | null; headers: string[]; rows: string[][] }) {
  status.value = `Loaded ${event.fileName ?? "CSV data"} — ${event.headers.length} columns × ${event.rows.length} rows.`
}

function onDownload(event: { fileName: string; text: string }) {
  status.value = `Download prepared: ${event.fileName} (${event.text.length} characters).`
}

function onError(error: { code: string }) {
  status.value = `Viewer reported ${error.code}.`
}
</script>

<template>
  <OfficeThemeProvider :theme="theme" :locale="locale">
    <section v-if="bare" class="csv-page csv-page--bare" data-testid="csv-viewer-page">
      <section class="csv-page__section">
        <CsvViewer
          :data="sampleText"
          :height="undefined"
          :locale="locale"
          file-name="sales-pipeline.csv"
          search
          class="csv-page__viewer"
          @load="onLoad"
          @download="onDownload"
          @error="onError"
        />
      </section>
    </section>

    <DemoStageShell
      v-else
      title="CSV Viewer"
      icon="table"
      accent="xlsx"
      file-name="sales-pipeline.csv"
      page-test-id="csv-viewer-page"
      stage-class="product-surface"
      bar-label="CSV viewer controls"
    >
      <template #meta>
        <span class="ds-sr-only" data-testid="csv-page-status">{{ status }}</span>
      </template>

      <template #actions>
        <label class="ds-select-wrap">
          <span class="ds-sr-only">主题</span>
          <select v-model="theme" class="ds-select" aria-label="主题" data-testid="csv-page-theme">
            <option value="light">浅色</option>
            <option value="dark">深色</option>
            <option value="system">系统</option>
          </select>
        </label>
        <label class="ds-select-wrap">
          <span class="ds-sr-only">语言</span>
          <select v-model="locale" class="ds-select" aria-label="语言" data-testid="csv-page-locale">
            <option value="en">EN</option>
            <option value="zh-CN">中文</option>
          </select>
        </label>
        <label class="ds-select-wrap">
          <span class="ds-sr-only">高度</span>
          <select v-model.number="height" class="ds-select" aria-label="高度" data-testid="csv-page-height">
            <option :value="420">420px</option>
            <option :value="560">560px</option>
            <option :value="700">700px</option>
          </select>
        </label>
      </template>

      <div class="csv-demo__stage">
        <CsvViewer
          :data="sampleText"
          :height="height"
          :locale="locale"
          file-name="sales-pipeline.csv"
          search
          class="csv-demo__viewer"
          @load="onLoad"
          @download="onDownload"
          @error="onError"
        />
      </div>

      <template #footer>
        <div class="csv-demo__foot-head">
          <span class="csv-demo__foot-title">Empty / error / loading states</span>
          <span class="csv-demo__foot-meta">{{ stats }} · {{ status }}</span>
        </div>
        <div class="csv-demo__states">
          <article class="csv-demo__state-card">
            <h3>Empty</h3>
            <CsvViewer :height="300" :locale="locale" class="csv-demo__viewer-card" />
          </article>
          <article class="csv-demo__state-card">
            <h3>Parse error</h3>
            <CsvViewer
              :data="brokenText"
              :height="300"
              :locale="locale"
              class="csv-demo__viewer-card"
            />
          </article>
          <article class="csv-demo__state-card">
            <h3>Loading</h3>
            <CsvViewer
              :data="sampleText"
              :height="300"
              :locale="locale"
              loading
              class="csv-demo__viewer-card"
            />
          </article>
        </div>
      </template>
    </DemoStageShell>
  </OfficeThemeProvider>
</template>

<style scoped>
.csv-page {
  display: flex;
  flex-direction: column;
  gap: 28px;
  width: 100%;
  max-width: 1280px;
  margin: 0 auto;
  padding: 28px 24px 48px;
  min-width: 0;
}
.csv-page__header {
  display: flex;
  flex-wrap: wrap;
  justify-content: space-between;
  gap: 20px;
}
.csv-page__eyebrow {
  margin: 0 0 4px;
  color: var(--muted-foreground);
  font-size: 12px;
  letter-spacing: 0.04em;
  text-transform: uppercase;
}
.csv-page__header h1 {
  margin: 0 0 8px;
  font-size: 26px;
}
.csv-page__lead {
  max-width: 720px;
  margin: 0;
  color: var(--muted-foreground);
  line-height: 1.6;
}
.csv-page__lead code {
  font-size: 0.92em;
}
.csv-page__controls {
  display: flex;
  flex-wrap: wrap;
  align-content: flex-start;
  gap: 10px;
}
.csv-page__controls label {
  display: flex;
  flex-direction: column;
  gap: 4px;
  color: var(--muted-foreground);
  font-size: 12px;
}
.csv-page__controls select {
  min-width: 110px;
  padding: 5px 8px;
  border: 0.5px solid var(--border);
  border-radius: var(--radius-md);
  background: var(--background);
  color: var(--foreground);
  font-size: 12px;
}
.csv-page__status {
  margin: 0;
  padding: 7px 12px;
  border: 0.5px solid var(--border);
  border-radius: var(--radius-md);
  background: var(--surface-subtle);
  color: var(--muted-foreground);
  font-size: 12px;
}
.csv-page__section {
  display: flex;
  flex-direction: column;
  gap: 10px;
  min-width: 0;
}
.csv-page__section-heading h2 {
  margin: 0 0 4px;
  font-size: 15px;
  font-weight: 650;
}
.csv-page__section-heading p {
  margin: 0;
  color: var(--muted-foreground);
  font-size: 13px;
  line-height: 1.5;
}
.csv-page__viewer {
  border: 0.5px solid var(--border);
  border-radius: var(--radius-lg);
  box-shadow: var(--shadow-sm);
  overflow: hidden;
}
.csv-demo__stage {
  display: flex;
  flex: 1;
  flex-direction: column;
  height: 100%;
  min-height: 0;
  min-width: 0;
  overflow: auto;
}
.csv-demo__viewer {
  flex: 1 1 auto;
  min-height: 0;
  min-width: 0;
}
.csv-demo__foot-head {
  display: flex;
  flex-wrap: wrap;
  align-items: center;
  justify-content: space-between;
  gap: 8px 16px;
  margin-bottom: 12px;
}
.csv-demo__foot-title {
  color: var(--foreground);
  font-size: 12px;
  font-weight: 600;
  letter-spacing: -0.01em;
}
.csv-demo__foot-meta {
  color: var(--muted-foreground);
  font-size: 12px;
}
.csv-demo__states {
  display: grid;
  grid-template-columns: repeat(auto-fit, minmax(280px, 1fr));
  gap: 12px;
}
.csv-demo__state-card {
  display: flex;
  flex-direction: column;
  gap: 8px;
  padding: 10px;
  border: 0.5px solid var(--border);
  border-radius: var(--radius-md);
  background: var(--background);
  min-width: 0;
}
.csv-demo__state-card h3 {
  margin: 0;
  font-size: 11px;
  font-weight: 600;
  letter-spacing: 0.04em;
  text-transform: uppercase;
  color: var(--muted-foreground);
}
.csv-demo__viewer-card {
  border: 0.5px solid var(--border);
  border-radius: var(--radius-sm);
  overflow: hidden;
}
.csv-page--bare {
  height: 100%;
  box-sizing: border-box;
  max-width: none;
  padding: 17px;
  gap: 0;
}
.csv-page--bare .csv-page__section {
  height: 100%;
}
.csv-page--bare .csv-page__viewer,
.csv-page--bare :deep(.office-csv-viewer) {
  height: 100%;
  block-size: 100%;
}
@media (max-width: 720px) {
  .csv-page {
    padding: 20px 14px 36px;
  }
  .csv-page__controls {
    width: 100%;
  }
}
</style>
