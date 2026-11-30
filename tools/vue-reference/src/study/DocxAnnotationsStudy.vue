<script setup lang="ts">
import { onMounted, ref } from "vue";
import DocxEditor from "../../../../packages/vue-docx/src/components/DocxEditor.vue";
import { useDocxEditor } from "../../../../packages/vue-docx/src/composables/useDocxEditor";

const params = new URLSearchParams(window.location.search);
const state = params.get("state") ?? "default";
const theme = params.get("theme") === "dark" ? "dark" : "light";
const doc = params.get("doc") ?? "review-threads.docx";
const editor = useDocxEditor({
  initialShowComments: ["comments-open", "active-comment", "resolved", "both-open", "read-only"].includes(state),
  initialShowTrackedChanges: ["tracked-insert", "tracked-delete", "tracked-format", "both-open", "read-only"].includes(state),
  initialDocumentTheme: theme === "dark" ? "dark" : "light",
});
const ready = ref(false);
onMounted(async () => {
  const response = await fetch(`/samples/${doc}`);
  const buffer = await response.arrayBuffer();
  await editor.importDocxFile(new File([buffer], doc, { type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" }));
  ready.value = true;
  document.documentElement.dataset.studyReady = "true";
});
</script>

<template>
  <main class="docx-annotations-surface" :data-study-state="state">
    <section class="docx-annotations-stage" data-study-stage>
      <div class="docx-annotations-editor">
        <DocxEditor
          v-if="ready"
          :editor="editor"
          :editable="state !== 'read-only'"
          :show-toolbar="false"
          :is-dark="theme === 'dark'"
        />
      </div>
    </section>
  </main>
</template>
