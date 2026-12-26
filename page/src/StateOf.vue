<script setup lang="ts">
import type { Words } from "./i18n";
import type { State } from "./requests";

defineProps<{ state: State; w: Words }>();
/** A sign beside the word, never the color alone. */
const SIGNS: Record<State, string> = {
  waits: "M12 7v5l3 2M12 3a9 9 0 100 18 9 9 0 000-18",
  changed:
    "M4 12a8 8 0 0113.7-5.6L20 8M20 4v4h-4M20 12a8 8 0 01-13.7 5.6L4 16M4 20v-4h4",
  approved: "M5 12.5l4.5 4.5L19 7.5",
  refused: "M6 6l12 12M18 6L6 18",
};
</script>

<template>
  <span class="state" :class="state">
    <svg viewBox="0 0 24 24" aria-hidden="true"><path :d="SIGNS[state]" /></svg>
    {{ w.states[state] }}
  </span>
</template>
