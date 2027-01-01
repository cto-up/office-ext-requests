<script setup lang="ts">
import type { AppBoard } from "office-ext-sdk";
import {
  computed,
  nextTick,
  onMounted,
  reactive,
  ref,
  useTemplateRef,
} from "vue";
import type { Words } from "./i18n";
import {
  draftOf,
  KINDS,
  MAX_TITLE,
  wrongIn,
  type Draft,
  type Request,
} from "./requests";

const props = defineProps<{
  me: string;
  people: AppBoard["people"];
  /** The one that is changed; none for a new one. */
  of?: Request;
  /** What a new one is called at first. */
  title?: string;
  /** Why it was not saved. */
  why: string;
  w: Words;
}>();
const emit = defineEmits<{ send: [draft: Draft]; cancel: [] }>();

const draft = reactive(draftOf(props.of, props.title));
/** Whoever asked never approves: Office refuses it too. */
const askers = props.of?.askers ?? [props.me];
const choices = computed(() =>
  props.people.filter((p) => !askers.includes(p.id)),
);
if (!choices.value.some((p) => p.id === draft.approver)) draft.approver = "";

const form = useTemplateRef<HTMLElement>("form");
const tried = ref(false);
const wrong = computed(() => (tried.value ? wrongIn(draft) : {}));
const says = (key: keyof Draft) => {
  const code = wrong.value[key];
  return code ? props.w.wrong[code] : "";
};

async function send() {
  tried.value = true;
  if (!Object.keys(wrong.value).length) return emit("send", { ...draft });
  await nextTick();
  form.value?.querySelector<HTMLElement>("[data-wrong]")?.focus();
}
onMounted(() =>
  form.value
    ?.querySelector<HTMLElement>(props.of ? "select" : "input:checked")
    ?.focus(),
);
const enter = (e: KeyboardEvent) => void (e.isComposing || send());
</script>

<template>
  <section ref="form" class="form" :aria-label="of ? w.editing : w.add">
    <h2>{{ of ? w.editing : w.add }}</h2>
    <p class="muted">{{ w.whole }}</p>
    <p v-if="of?.decision" class="notice">{{ w.empties }}</p>
    <p v-if="!choices.length" role="alert" class="alert">{{ w.alone }}</p>
    <template v-else>
      <fieldset>
        <legend>{{ w.kind }}</legend>
        <label v-for="kind in KINDS" :key="kind">
          <input v-model="draft.kind" type="radio" name="kind" :value="kind" />
          {{ w.kinds[kind] }}
        </label>
      </fieldset>
      <office-field
        v-if="draft.kind !== 'leave'"
        key="title"
        v-model="draft.title"
        :label="w.what[draft.kind]"
        :max="MAX_TITLE"
        :error="wrong.title === 'long' ? '' : says('title')"
        :data-wrong="wrong.title"
        @keydown.enter="enter"
      />
      <office-field
        v-if="draft.kind === 'purchase'"
        key="amount"
        v-model="draft.amount"
        :label="w.amount"
        :hint="w.amountHint"
        :error="says('amount')"
        :data-wrong="wrong.amount"
        @keydown.enter="enter"
      />
      <div v-if="draft.kind === 'leave'" class="days">
        <office-field
          v-model="draft.from"
          type="date"
          :label="w.from"
          :error="says('from')"
          :data-wrong="wrong.from"
        />
        <office-field
          v-model="draft.to"
          type="date"
          :label="w.to"
          :error="says('to')"
          :data-wrong="wrong.to"
        />
      </div>
      <div class="pick">
        <label for="approver">{{ w.approver }}</label>
        <select
          id="approver"
          v-model="draft.approver"
          :aria-invalid="!!wrong.approver"
          aria-describedby="approver-wrong"
          :data-wrong="wrong.approver"
        >
          <option value="" disabled>{{ w.choose }}</option>
          <option v-for="p in choices" :key="p.id" :value="p.id">
            {{ p.name }}
          </option>
        </select>
        <p id="approver-wrong" role="alert" class="alert small">
          {{ says("approver") }}
        </p>
      </div>
    </template>
    <p v-if="why" role="alert" class="alert">{{ why }}</p>
    <div class="line">
      <office-button v-if="choices.length" look="primary" @click="send">{{
        of ? w.save : w.send
      }}</office-button>
      <office-button look="quiet" @click="emit('cancel')">{{
        w.cancel
      }}</office-button>
    </div>
  </section>
</template>
