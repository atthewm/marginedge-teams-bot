/**
 * Scheduler for automated reports.
 * Uses node cron to fire reports at configured times in Central Time.
 * Posts results to registered Teams channels via proactive messaging.
 */

import cron from "node-cron";
import type { App } from "@microsoft/teams.apps";
import type { MarginEdgeMcpClient } from "../mcp/client.js";
import { getChannel, CHANNEL_NAMES } from "../proactive/store.js";
import {
  recentInvoicesSummary,
  weeklyInvoiceSummary,
  vendorSummary,
  categorySummary,
} from "../reports/index.js";

async function sendToChannel(
  app: App,
  channelName: string,
  message: string
): Promise<void> {
  const channel = getChannel(channelName);
  if (!channel) {
    console.log(
      `[Scheduler] Channel "${channelName}" not registered. Run "register ${channelName}" in that channel.`
    );
    return;
  }

  try {
    await app.send(channel.conversationId, { type: "message", text: message });
    console.log(
      `[Scheduler] Sent report to #${channelName}`
    );
  } catch (err) {
    console.log(
      `[Scheduler] Failed to send to #${channelName}: ${(err as Error).message}`
    );
  }
}

export function startScheduler(
  app: App,
  mcp: MarginEdgeMcpClient,
  timezone: string
): void {
  console.log(`[Scheduler] Starting with timezone: ${timezone}`);

  const opts = { timezone };

  // 6:00 AM Daily: Recent invoices summary (last 7 days) → #finance
  cron.schedule(
    "0 6 * * *",
    async () => {
      const report = await recentInvoicesSummary(mcp);
      await sendToChannel(app, CHANNEL_NAMES.FINANCE, report);
    },
    opts
  );

  // 7:00 AM Monday: Weekly invoice summary → #finance
  cron.schedule(
    "0 7 * * 1",
    async () => {
      const report = await weeklyInvoiceSummary(mcp);
      await sendToChannel(app, CHANNEL_NAMES.FINANCE, report);
    },
    opts
  );

  // 6:00 AM Daily: Vendor summary → #ops
  cron.schedule(
    "0 6 * * *",
    async () => {
      const report = await vendorSummary(mcp);
      await sendToChannel(app, CHANNEL_NAMES.OPS, report);
    },
    opts
  );

  // 8:00 AM Monday: Category summary → #finance
  cron.schedule(
    "0 8 * * 1",
    async () => {
      const report = await categorySummary(mcp);
      await sendToChannel(app, CHANNEL_NAMES.FINANCE, report);
    },
    opts
  );

  console.log("[Scheduler] All jobs registered:");
  console.log("  6:00 AM Daily   Invoice summary (last 7 days) → #finance");
  console.log("  7:00 AM Monday  Weekly invoice report → #finance");
  console.log("  6:00 AM Daily   Vendor summary → #ops");
  console.log("  8:00 AM Monday  Category summary → #finance");
}
