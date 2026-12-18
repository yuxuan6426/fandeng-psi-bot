import { useEffect, useState } from "react";
import { t } from "@/lib/i18n";
import { AdminOnly } from "../../AdminOnly";
import { AutomaticRecoverySettings } from "../../AutomaticRecoverySettings";
import { ContinueAfterLimitSetting } from "../../ContinueAfterLimitSetting";
import { DecisionModelSettings } from "../../DecisionModelSettings";
import { EnginesSettings, OwnSignInSettings } from "../../EnginesSettings";
/* asc-bot-forge:start:aipage-imports */
import { BOT_PRODUCT_MODE } from "@/lib/bot-product";
import { BotConnectorsPanel } from "../BotConnectorsPanel";
import { BotModelProviders } from "../BotModelProviders";
/* asc-bot-forge:end:aipage-imports */
import { ImageGenerationSettings } from "../../ImageGenerationSettings";
import { SettingsFoldRow, SettingsGroup, SettingsRows } from "../../SettingsPrimitives";
import { VideoGenerationSettings } from "../../VideoGenerationSettings";
import { KEY_SECTIONS } from "../../keys/key-catalog";
import { KEYS_ANCHOR_FOR_FOCUS } from "../../keys/key-focus";
import { KeysPage } from "../../keys/KeysPage";
import { AdvancedSection } from "../AdvancedSection";
import { useSettingsShell } from "../settings-shell";
import { useOwnerOrAdmin } from "@/lib/use-owner-or-admin";

export function AiPage() {
  const { ctx, anchor } = useSettingsShell();
  const [more, setMore] = useState(false);
  // Simple ends after Providers: Other services is one closed fold row, so the page fits one window.
  const asksForKeys = anchor === "ai-keys" || anchor === KEYS_ANCHOR_FOR_FOCUS;
  const [services, setServices] = useState(ctx.advanced || asksForKeys);
  useEffect(() => { if (asksForKeys) setServices(true); }, [asksForKeys]);
  const shown = ctx.advanced || services;
  const count = KEY_SECTIONS.filter((section) => section.id !== "ai").length;
  const member = useOwnerOrAdmin() === false;
  return <>
    {member && <OwnSignInSettings />}
    <AdminOnly>
      <div data-settings-block="providers" className="flex scroll-mt-4 flex-col gap-6">
        {/* asc-bot-forge:start:aipage-render */}{BOT_PRODUCT_MODE ? (<div className="flex flex-col gap-6"><BotConnectorsPanel /><BotModelProviders /></div>) : (<EnginesSettings simple more={{ id: "ai-more", open: more, onToggle: () => setMore((open) => !open) }} />)}{/* asc-bot-forge:end:aipage-render */}
      </div>
      {!ctx.advanced && (
        <SettingsGroup block="ai-keys-fold">
          <SettingsRows>
            <SettingsFoldRow id="ai-other-services" title={t("settings.ai.otherServices")} subtitle={t("settings.ai.otherServicesLine")} value={String(count)} open={shown} onToggle={() => setServices(!shown)} />
          </SettingsRows>
        </SettingsGroup>
      )}
      {shown && (
        <SettingsGroup label={ctx.advanced ? t("settings.ai.otherServices") : undefined} description={t("settings.ai.otherServicesLine")} block="ai-keys">
          <KeysPage bare exclude={anchor === "ai-keys" ? [] : ["ai"]} />
        </SettingsGroup>
      )}
      <AdvancedSection anchor="backup-model"><SettingsGroup label={t("settings.ai.backupModel")} block="backup-model"><AutomaticRecoverySettings /></SettingsGroup><SettingsGroup label={t("settings.continueAfterLimit.group")} block="continue-after-limit"><ContinueAfterLimitSetting /></SettingsGroup></AdvancedSection>
      <AdvancedSection anchor="routing"><DecisionModelSettings /></AdvancedSection>
      <AdvancedSection anchor="images"><ImageGenerationSettings /></AdvancedSection>
      <AdvancedSection anchor="videos"><VideoGenerationSettings /></AdvancedSection>
    </AdminOnly>
  </>;
}
