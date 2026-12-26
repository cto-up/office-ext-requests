<script setup lang="ts">
import type { AppBoard, OfficeApp } from "office-app-sdk";
import { computed, nextTick, ref, useTemplateRef } from "vue";
import type { Words } from "./i18n";
import RequestForm from "./RequestForm.vue";
import {
  changeOf,
  decide,
  gone,
  MAX_REASON,
  mayDecide,
  undecides,
  undoOf,
  type Decision,
  type Draft,
  type Request,
} from "./requests";
import type { Says } from "./says";
import StateOf from "./StateOf.vue";
import type { Requests } from "./useRequests";

const props = defineProps<{
  app: OfficeApp;
  request: Request;
  board: AppBoard;
  change: Requests["change"];
  says: Says;
  w: Words;
}>();
const { userId: me } = props.app.context.me;

const people = computed(() => props.board.people);
const about = computed(() => props.says.about(props.request));
const done = computed(() => props.request.card.status === "DONE");
const mine = computed(
  () => props.board.canChange && !done.value && mayDecide(props.request, me),
);
const left = computed(() => gone(props.request, people.value).length > 0);
/** Where the request stands, in one sentence that says what to do. */
const stands = computed(() => {
  const { request, w, says } = props;
  if (request.decision || done.value) return "";
  if (!request.approvers.length) return w.noApprover;
  if (left.value) return w.approverLeft;
  if (mayDecide(request, me)) return w.waitsForYou;
  const who = says.names(request.approvers, people.value);
  return who && w.waitsFor(who);
});

const heading = useTemplateRef<HTMLElement>("heading");
const why = ref("");
const busy = ref(false);
const editing = ref(false);
const refusing = ref(false);
const reason = ref("");
const missing = ref(false);
const tooLong = computed(() => [...reason.value.trim()].length > MAX_REASON);

async function run(what: () => Promise<string>, then?: () => void) {
  if (busy.value) return;
  busy.value = true;
  why.value = "";
  why.value = await what();
  busy.value = false;
  if (why.value) return;
  then?.();
  // What they pressed is gone.
  await nextTick();
  heading.value?.focus();
}

/** What an approval was for is written with it: it stays when the amount
 * changes, and says then what had been approved. */
function decideIt(decision: Decision, words: string) {
  const change = decide(props.request, decision, words);
  void run(
    () => props.change(change, props.w.decided[decision], () => undoOf(change)),
    () => {
      refusing.value = false;
      reason.value = "";
    },
  );
}
const approve = () =>
  decideIt(
    "approved",
    about.value ? props.w.approvedFor(about.value) : props.w.approvedPlain,
  );
function refuse() {
  missing.value = !reason.value.trim();
  if (!missing.value && !tooLong.value)
    decideIt("refused", reason.value.trim());
}

function save(draft: Draft) {
  const { request, w, says } = props;
  // The person on leave is who asked, whoever changes the request.
  const asker =
    people.value.find((p) => p.id === request.askers[0])?.name ??
    says.names(request.askers, people.value);
  const change = changeOf(request, draft, w.leaveOf(asker));
  if (!change) return void (editing.value = false);
  const who = people.value.find((p) => p.id === draft.approver)!.name;
  void run(
    () =>
      props.change(
        change,
        undecides(request, change) ? w.savedAgain(who) : w.saved,
      ),
    () => (editing.value = false),
  );
}

const close = () => {
  const { status, columnId } = props.request.card;
  const { id } = props.request.card;
  void run(() =>
    props.change(
      { id, was: { status }, set: { status: "DONE" } },
      props.w.isDone,
      (now) => ({ id, was: { columnId: now.columnId }, set: { columnId } }),
    ),
  );
};
const open = () =>
  props.app
    .openCard(props.request.card.id)
    .catch((e: Error) => (why.value = e.message));
</script>

<template>
  <RequestForm
    v-if="editing"
    :me="me"
    :people="people"
    :of="request"
    :why="why"
    :w="w"
    @send="save"
    @cancel="((editing = false), (why = ''))"
  />
  <article v-else>
    <header>
      <h2 ref="heading" tabindex="-1" dir="auto">{{ request.card.title }}</h2>
      <p><StateOf :state="request.state" :w="w" /></p>
    </header>

    <dl>
      <div>
        <dt>{{ w.kindIs }}</dt>
        <dd>{{ w.kinds[request.kind] }}</dd>
      </div>
      <div v-if="request.amount !== null">
        <dt>{{ w.amount }}</dt>
        <dd>{{ about }}</dd>
      </div>
      <div v-else-if="about">
        <dt>{{ w.kinds.leave }}</dt>
        <dd>{{ about }}</dd>
      </div>
      <div v-if="says.names(request.askers, people)">
        <dt>{{ w.askedBy }}</dt>
        <dd>{{ says.names(request.askers, people) }}</dd>
      </div>
      <div v-if="says.names(request.approvers, people)">
        <dt>{{ w.approver }}</dt>
        <dd>{{ says.names(request.approvers, people) }}</dd>
      </div>
      <div v-if="request.decision === 'refused' && request.reason">
        <dt>{{ w.why }}</dt>
        <dd dir="auto">{{ request.reason }}</dd>
      </div>
    </dl>

    <p v-if="request.state === 'changed'" class="notice">
      {{ w.changedFor(request.reason) }}
    </p>
    <p v-if="stands">{{ stands }}</p>
    <p v-if="why" role="alert" class="alert">{{ why }}</p>

    <template v-if="mine && !request.decision">
      <div v-if="refusing" class="refusal">
        <office-field
          v-model="reason"
          multiline
          :label="w.why"
          :hint="w.whyHint"
          :max="MAX_REASON"
          :error="missing ? w.whyEmpty : ''"
          @input="missing = false"
        />
        <div class="line">
          <office-button look="primary" @click="refuse">{{
            w.refuseNow
          }}</office-button>
          <office-button look="quiet" @click="refusing = false">{{
            w.cancel
          }}</office-button>
        </div>
      </div>
      <div v-else class="line">
        <office-button look="primary" @click="approve">{{
          w.approve
        }}</office-button>
        <office-button @click="refusing = true">{{ w.refuse }}</office-button>
      </div>
    </template>

    <div class="line rest">
      <template v-if="board.canChange && !done">
        <office-button v-if="request.decision" @click="close">{{
          w.done
        }}</office-button>
        <office-button
          :look="left && !mine ? 'primary' : undefined"
          @click="editing = true"
          >{{ left ? w.chooseApprover : w.edit }}</office-button
        >
      </template>
      <office-button @click="open">{{ w.openCard }}</office-button>
    </div>
    <p class="muted small">{{ w.openCardHint }}</p>
  </article>
</template>
