import { BookmarkCheck, ClipboardCheck, FolderOpen, type LucideIcon } from "lucide-react";
import { useEffect, useRef, type MouseEvent, type RefObject } from "react";

import { botButtonTone } from "@/lib/bot-button";
import { startComposerDraft } from "@/lib/drafts";
import { type EffectivePlace } from "@/lib/place";
import { type Bot, type Message } from "@/state/store";
import { sameFields, useStoreSelector } from "@/state/store-select";
import { BotAvatar } from "./Avatar";
import { setupCardOpen } from "./SetupOffer";

export const WELCOME_DOCK = "absolute inset-0 z-[2] flex flex-col justify-center-safe overflow-y-auto overscroll-y-contain pb-4 pt-[var(--glass-top,3.5rem)] *:mx-auto *:w-full *:max-w-[47rem] *:shrink-0 [&_[data-composer-backdrop]]:hidden";
export const NO_ROWS: Message[] = [];

function seededGreeting(message: Message, bot: Bot): boolean {
  return message.role === "bot" && message.kind === "text" && message.at === bot.tasks?.find((task) => task.threadId === bot.threadId)?.createdAt;
}

export function useChatWelcome(bot: Bot, messages: readonly Message[], on: boolean): boolean {
  const state = useStoreSelector((s) => ({ queued: s.pendingQueued[bot.threadId], instances: s.instances, team: s.config?.team?.name }), sameFields);
  if (!on || bot.busy || bot.waitingForTeammates || bot.hasMore || state.queued?.length) return false;
  const only = messages[0];
  if (!only) return true;
  return messages.length === 1 && seededGreeting(only, bot) && !(only.setupOffer && setupCardOpen(bot, bot.threadId, state.instances, state.team));
}

const answeredCalls = new Set<string>();

function useComposerCall(head: RefObject<HTMLDivElement | null>, threadId: string, color: Bot["color"]) {
  useEffect(() => {
    const dock = head.current?.closest<HTMLElement>("[data-chat-welcome]");
    if (!dock || answeredCalls.has(threadId) || dock.querySelector("textarea")?.value) return;
    const stop = () => {
      delete dock.dataset.call;
      dock.removeEventListener("pointerdown", answer);
      dock.removeEventListener("keydown", answer);
    };
    const answer = () => { answeredCalls.add(threadId); stop(); };
    dock.dataset.call = "";
    dock.style.setProperty("--call-ring", botButtonTone(color).fill);
    dock.addEventListener("pointerdown", answer);
    dock.addEventListener("keydown", answer);
    return stop;
  }, [head, threadId, color]);
}

export function ChatWelcomeHead({ bot }: { bot: Bot }) {
  const head = useRef<HTMLDivElement>(null);
  useComposerCall(head, bot.threadId, bot.color);
  return (
    <div ref={head} data-chat-welcome-head className="flex flex-col items-center gap-3 px-4 pb-6 text-center">
      <BotAvatar bot={bot} state="idle" size={64} motion="none" motionKey={0} />
      <h2 className="mt-1 text-balance text-[28px] font-semibold leading-[34px] tracking-[-0.01em] text-ink">本月月结，咱们一步一步来</h2>
      <p className="text-pretty text-[14px] text-ink-secondary">我是{bot.name}。把本月资料文件夹路径发给我，我会整理结果，并把需要你判断的事项单独列出来。</p>
    </div>
  );
}

type Starter = { id: string; icon: LucideIcon; title: string; hint: string; start: string };
const STARTERS: Starter[] = [
  { id: "monthly-close", icon: FolderOpen, title: "开始本月做账", hint: "选择或粘贴本月资料文件夹", start: "我想开始本月做账。请引导我选择或粘贴本月资料文件夹路径。" },
  { id: "review", icon: ClipboardCheck, title: "查看核对摘要与异常项", hint: "先看需要我判断的差异", start: "请整理本次月结的核对摘要和异常项，用大白话列出错价、新品和跨月剔除事项，并说明每项需要我确认什么。" },
  { id: "learning", icon: BookmarkCheck, title: "确认并记住本次经验", hint: "逐项确认后再保存，下月继续使用", start: "请先展示本次可记住的经验，包括新品归类、真实进价或出版社折扣，并说明依据。等我逐项明确确认后，再保存。" },
];
const startText = (starter: Starter) => starter.start;

export function ChatWelcomeStarters({ bot, place: _place }: { bot: Bot; place: EffectivePlace }) {
  const start = (event: MouseEvent<HTMLButtonElement>, starter: Starter) => {
    const field = event.currentTarget.closest("main")?.querySelector<HTMLTextAreaElement>('[data-tour="composer"] textarea');
    startComposerDraft("bot:" + bot.id + ":" + bot.threadId, startText(starter), STARTERS.map(startText));
    field?.focus();
    requestAnimationFrame(() => field?.setSelectionRange(field.value.length, field.value.length));
  };
  return (
    <div data-chat-welcome-starters className="@container px-4">
      <ul aria-label="月结常用操作" className="grid grid-cols-1 gap-2 @md:grid-cols-2">
        {STARTERS.map((starter) => (
          <li key={starter.id} className="contents">
            <button type="button" data-starter={starter.id} onClick={(event) => start(event, starter)}
              className="group/starter flex min-w-0 items-center gap-3 rounded-xl bg-ink/[0.04] px-3.5 py-2.5 text-start hover:bg-ink/[0.07]">
              <starter.icon size={16} aria-hidden="true" className="shrink-0 text-ink-tertiary" />
              <span className="min-w-0">
                <span className="block truncate text-[14px] font-medium text-ink-secondary group-hover/starter:text-ink">{starter.title}</span>
                <span className="block truncate text-[12px] text-ink-tertiary">{starter.hint}</span>
              </span>
            </button>
          </li>
        ))}
      </ul>
    </div>
  );
}