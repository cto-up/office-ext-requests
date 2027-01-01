<script setup lang="ts">
import type { AppOpenedFrom, OfficeApp } from "office-ext-sdk";
import type { ListItem, OfficeToast } from "office-ext-sdk/parts";
import { computed, onBeforeUnmount, ref, useTemplateRef, watch } from "vue";
import { wordsFor } from "./i18n";
import { NEW, pathOf, placeOf, type Place } from "./place";
import RequestForm from "./RequestForm.vue";
import { cardOf, requestOf, ROWS, TABS, TYPE, type Draft } from "./requests";
import RequestView from "./RequestView.vue";
import { saysOf } from "./says";
import { useRequests } from "./useRequests";

const props = defineProps<{ app: OfficeApp }>();
const { locale, me, page } = props.app.context;
const w = wordsFor(locale);
const says = saysOf(w, locale, me.userId);

const toast = useTemplateRef<OfficeToast>("toast");
const say = (sentence: string, undo?: () => void) =>
  toast.value?.show(sentence, undo);
const { board, cards, lists, failed, load, stop, change } = useRequests(
  props.app,
  w,
  say,
);

const place = ref<Place>(placeOf(page?.path ?? ""));
/** The card whose button opened the page: the new request has its title. */
const from = ref<AppOpenedFrom["card"]>(props.app.context.card);
const stopPlace = props.app.onNavigate((path, { card }) => {
  from.value = card;
  place.value = placeOf(path);
});
function go(to: Partial<Place>) {
  from.value = undefined;
  place.value = { ...place.value, ...to };
  props.app.navigate(pathOf(place.value));
}
onBeforeUnmount(() => {
  stopPlace();
  stop();
});
void load().then(() => {
  // Most people decide on nothing: they come for their own.
  if (!page?.path && !lists.value.you.length && lists.value.yours.length)
    place.value = { ...place.value, tab: "yours" };
});

const rows = ref(ROWS);
watch(
  () => place.value.tab,
  () => (rows.value = ROWS),
);
const all = computed(() => lists.value[place.value.tab]);
const items = computed<ListItem[]>(() =>
  all.value.slice(0, rows.value).map((r) => {
    const by =
      place.value.tab === "yours"
        ? ""
        : says.names(r.askers, board.value!.people);
    return {
      id: r.card.id,
      title: r.card.title,
      text: [w.kinds[r.kind], says.about(r), by && `${w.askedBy} ${by}`]
        .filter(Boolean)
        .join(" · "),
      note:
        place.value.tab === "you" && r.state === "waits"
          ? ""
          : r.card.status === "DONE" && r.state !== "refused"
            ? w.closed
            : r.state === "changed"
              ? w.changed
              : w.states[r.state],
    };
  }),
);
const empty = computed(() =>
  board.value?.canChange ? w.empty[place.value.tab] : w.emptyRead,
);
const open = computed(() => {
  const card = cards.value.get(place.value.id);
  return card?.type === TYPE ? requestOf(card) : undefined;
});
const making = computed(() => place.value.id === NEW && board.value?.canChange);

const why = ref("");
const busy = ref(false);
/** Office shows the card before it is made. */
async function make(draft: Draft) {
  if (busy.value) return;
  busy.value = true;
  why.value = "";
  const { people } = board.value!;
  const name = (id: string) => people.find((p) => p.id === id)?.name ?? me.name;
  try {
    await props.app.action("cards.create", {
      cards: [cardOf(draft, me.userId, w.leaveOf(name(me.userId)))],
    });
    go({ tab: "yours", id: "" });
    say(w.sent(name(draft.approver)));
  } catch (e) {
    if ((e as { code?: string }).code !== "cancelled")
      why.value = (e as Error).message;
  } finally {
    busy.value = false;
  }
}
</script>

<template>
  <main :aria-busy="!board && !failed" :class="{ reading: place.id }">
    <div class="top">
      <h1>{{ w.title }}</h1>
      <p v-if="failed" role="alert" class="alert">
        {{ failed }}
        <office-button @click="load">{{ w.retry }}</office-button>
      </p>
      <p v-else-if="!board" class="muted" role="status">{{ w.loading }}</p>
      <office-button
        v-else-if="board.canChange"
        look="primary"
        @click="((why = ''), go({ id: NEW }))"
        >{{ w.add }}</office-button
      >
      <p v-else class="muted">{{ w.readOnly }}</p>
    </div>
    <office-split
      v-if="board"
      :open="!!place.id"
      :text-none="w.none"
      :text-list="w.lists"
      :text-detail="w.request"
      @back="go({ id: '' })"
    >
      <div slot="list">
        <div class="tabs" role="group" :aria-label="w.lists">
          <button
            v-for="tab in TABS"
            :key="tab"
            type="button"
            :aria-pressed="tab === place.tab"
            @click="go({ tab, id: '' })"
          >
            {{ w.tab[tab] }}
            <span class="count">{{ lists[tab].length }}</span>
          </button>
        </div>
        <p v-if="board.truncated" class="muted small note">{{ w.truncated }}</p>
        <office-list
          pick
          :label="w.tab[place.tab]"
          :items="items"
          :state="all.length > rows ? 'more' : ''"
          :picked="place.id"
          :text-empty="empty"
          @pick="go({ id: $event.detail.id })"
          @more="rows += ROWS"
        />
      </div>
      <RequestForm
        v-if="making"
        :key="from?.id"
        :title="from?.title"
        :me="me.userId"
        :people="board.people"
        :why="why"
        :w="w"
        @send="make"
        @cancel="go({ id: '' })"
      />
      <RequestView
        v-else-if="open"
        :key="open.card.id"
        :app="app"
        :request="open"
        :board="board"
        :change="change"
        :says="says"
        :w="w"
      />
      <p v-else-if="place.id" role="status">
        {{ place.id === NEW ? w.readOnly : w.gone }}
      </p>
    </office-split>
    <office-toast ref="toast" />
  </main>
</template>
