<script setup lang="ts">
import { CsvViewer } from "@arcships/vue-ui";

const CSV = [
  "Name,Team,Amount,Notes",
  'Alice,Alpha,"1,200",First row',
  "Bob,Beta,900,Second row",
  "Carla,Alpha,1500,Third row",
].join("\n");

defineProps<{ cellWidth: number }>();
</script>

<template>
  <div :style="{ width: `${cellWidth}px`, height: '560px' }">
    <CsvViewer :data="CSV" search class="h-full" />
  </div>
</template>
