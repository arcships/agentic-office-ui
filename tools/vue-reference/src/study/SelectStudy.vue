<script setup lang="ts">
/*
 * Select study subject (issue #265): the current OfficeSelect rendered for the
 * same state ids as the upstream reference study route.
 */
import { computed, onMounted, ref } from "vue";
import {
  OfficeSelect,
  type OfficeSelectEntry,
  type OfficeSelectOption,
  type OfficeControlSize,
} from "@arcships/vue-ui";

import fixtureSource from "../../../select-study/fixtures.json";

interface Option {
  value: string;
  label: string;
  disabled?: boolean;
}

interface Group {
  label: string;
  options: Option[];
}

interface FormatFixtures {
  label: string;
  value: string;
  placeholder: string;
  groups: Group[];
}

interface FontFixtures {
  label: string;
  value: string;
  placeholder: string;
  options: string[];
}

const fixtures = fixtureSource as { formats: FormatFixtures; fonts: FontFixtures };
const state = new URLSearchParams(window.location.search).get("state") ?? "open";

const formatGroups = fixtures.formats.groups;

const groupedOptions: OfficeSelectEntry[] = formatGroups.flatMap((group, index) => {
  const entry: OfficeSelectEntry = {
    type: "group",
    label: group.label,
    options: group.options as OfficeSelectOption[],
  };
  return index > 0 ? [{ type: "separator" } as OfficeSelectEntry, entry] : [entry];
});

const flatFormats: OfficeSelectOption[] = formatGroups.flatMap(
  (group) => group.options as OfficeSelectOption[],
);
const fonts: OfficeSelectOption[] = fixtures.fonts.options.map((font) => ({
  value: font,
  label: font,
}));

const size = computed<OfficeControlSize>(() => {
  if (state === "trigger-sm") return "sm";
  if (state === "trigger-lg") return "lg";
  return "default";
});

const disabled = computed(() => state === "trigger-disabled");
const invalid = computed(() => state === "trigger-invalid");

const defaultValue = computed(() => {
  if (state === "trigger-placeholder" || state === "placeholder-open") return "";
  if (state === "checked" || state === "popper") return "pdf";
  if (state === "grouped") return "md";
  if (state === "scroll" || state === "scroll-bottom") return fixtures.fonts.value;
  return "word";
});

const model = ref(defaultValue.value);

const isFontState = computed(
  () => state === "scroll" || state === "scroll-bottom",
);

const options = computed<OfficeSelectEntry[]>(() =>
  isFontState.value ? fonts : groupedOptions,
);

const placeholder = computed(() =>
  isFontState.value ? fixtures.fonts.placeholder : fixtures.formats.placeholder,
);

const ariaLabel = computed(() =>
  isFontState.value ? fixtures.fonts.label : fixtures.formats.label,
);

const width = computed(() => (state === "trigger-sm" ? 240 : state === "trigger-lg" ? 360 : 320));

onMounted(() => {
  document.documentElement.dataset.studyReady = "true";
});
</script>

<template>
  <main class="study-surface" :data-study-state="state">
    <section class="study-stage" data-study-stage :style="{ width: `${width + 48}px` }">
      <OfficeSelect
        v-model="model"
        :options="options"
        :placeholder="placeholder"
        :aria-label="ariaLabel"
        :size="size"
        :disabled="disabled"
        :invalid="invalid"
        side="bottom"
        align="start"
      />
    </section>
  </main>
</template>
