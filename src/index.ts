#!/usr/bin/env node

import { appendFileSync } from "node:fs";
import { App } from "@microsoft/teams.apps";
import { loadConfig } from "./config/index.js";
import { MarginEdgeMcpClient } from "./mcp/client.js";
import {
  recentInvoicesSummary,
  weeklyInvoiceSummary,
  vendorSummary,
  categorySummary,
} from "./reports/index.js";

// Write activity log to persistent file on Azure for debugging
const LOG_FILE = "/home/LogFiles/bot-activity.log";
function logToFile(msg: string) {
  const line = `${new Date().toISOString()} ${msg}\n`;
  try { appendFileSync(LOG_FILE, line); } catch { /* not on Azure */ }
}
import { createChatPrompt, getMemory } from "./ai/prompt.js";
import { startScheduler } from "./scheduler/index.js";
import {
  registerChannel,
  getAllChannels,
  removeChannel,
} from "./proactive/store.js";
import {
  hasPermission,
  resolveRole,
  denyMessage,
  type Role,
  type RoleConfig,
} from "./auth/roles.js";

const log = (...args: unknown[]) => console.log("[Bot]", ...args);

const config = loadConfig();
log("Config loaded. MCP:", config.mcpServerUrl, "Model:", config.openaiModel);

const app = new App({
  clientId: config.botId,
  clientSecret: config.botPassword,
  tenantId: config.botTenantId,
  activity: { mentions: { stripText: true } },
  manifest: {
    name: { short: "MarginEdge Ops", full: "MarginEdge Back Office Operations Bot" },
    bots: [{
      botId: config.botId,
      scopes: ["personal", "team", "groupChat"],
    }],
  },
});

const mcp = new MarginEdgeMcpClient(config.mcpServerUrl, config.mcpApiKey);

let prompt: ReturnType<typeof createChatPrompt>["prompt"];
try {
  const ai = createChatPrompt(config);
  prompt = ai.prompt;
  log("AI prompt initialized");
} catch (err) {
  log("AI prompt init failed:", (err as Error).message);
  prompt = null as unknown as typeof prompt;
}

const roleConfig: RoleConfig = {
  adminGroupId: config.adminGroupId,
  managerGroupId: config.managerGroupId,
};

mcp.connect().catch((err) => {
  log("MCP connect failed, will retry on first message:", err.message);
});

// Activity log for diagnostics
const activityLog: Array<{ time: string; type: string; from: string; convType: string; text: string }> = [];

// Log EVERY incoming activity and handle channel messages
// Teams SDK v2 does NOT route channel messages to app.message() or app.on("message").
// Channel messages only arrive via app.on("activity"). Personal messages pass through via next().
app.on("activity", async ({ activity, send, next }) => {
  const entry = {
    time: new Date().toISOString(),
    type: String(activity.type ?? "unknown"),
    from: activity.from?.name ?? activity.from?.id ?? "?",
    convType: String(activity.conversation?.conversationType ?? "?"),
    text: String((activity as unknown as Record<string, unknown>).text ?? "").slice(0, 100),
  };
  activityLog.push(entry);
  if (activityLog.length > 50) activityLog.shift();
  log("ACTIVITY:", JSON.stringify(entry));
  logToFile("ACTIVITY: " + JSON.stringify(entry));

  // Personal messages pass through to app.message() handlers
  if (
    String(activity.type) !== "message" ||
    String(activity.conversation?.conversationType) === "personal"
  ) {
    await next();
    return;
  }

  // Channel message handling below
  {
    const raw = String((activity as unknown as Record<string, unknown>).text ?? "");
    const text = raw.replace(/<at[^>]*>.*?<\/at>/gi, "").trim();
    logToFile("CHANNEL_MSG: stripped=" + text);

    if (text.length < 2) return;

    const lower = text.toLowerCase();

    try {
      // Help
      if (lower === "help" || lower === "?") {
        await send(
          "**MarginEdge Operations Bot**\n\n" +
          "**Commands:**\n" +
          "**health** : System health check\n" +
          "**invoices** : Recent invoices (last 7 days)\n" +
          "**invoices [start] [end]** : Invoices for date range (YYYY MM DD)\n" +
          "**vendors** : List all vendors\n" +
          "**products** : List all products\n" +
          "**categories** : List all categories\n" +
          "**status** : Authentication status\n\n" +
          "**Reports:**\n" +
          "**test invoices** : Invoice summary report\n" +
          "**test weekly** : Weekly invoice report\n" +
          "**test vendors** : Vendor summary report\n" +
          "**test categories** : Category summary report\n" +
          "**test all** : Run all reports\n\n" +
          "**Admin:**\n" +
          "**register [channel]** : Register this channel for reports\n" +
          "**channels** : List registered channels\n\n" +
          "Or just ask me anything in plain English!"
        );
        return;
      }

      // Register
      const registerMatch = lower.match(/^register\s+(\S+)$/);
      if (registerMatch) {
        const channelName = registerMatch[1];
        const conversationId = activity.conversation?.id ?? "";
        const serviceUrl = String((activity as unknown as Record<string, unknown>).serviceUrl ?? "");
        const userName = activity.from?.name ?? "unknown";
        if (!conversationId) { await send("Could not detect conversation ID."); return; }
        const reg = registerChannel(channelName, conversationId, serviceUrl, userName);
        await send(
          `**Channel Registered**\n\n` +
          `Name: **${reg.name}**\n` +
          `Conversation ID: \`${reg.conversationId}\`\n` +
          `Registered by: ${reg.registeredBy}\n\n` +
          `This channel will now receive scheduled reports targeted to **#${channelName}**.`
        );
        return;
      }

      // Channels
      if (lower === "channels") {
        const channels = getAllChannels();
        const entries = Object.entries(channels);
        if (entries.length === 0) { await send("No channels registered."); return; }
        let msg = `**Registered Channels (${entries.length})**\n\n`;
        for (const [name, reg] of entries) {
          msg += `**${name}**: registered by ${reg.registeredBy}\n`;
        }
        await send(msg);
        return;
      }

      // Test reports
      const testMatch = lower.match(/^test\s+(invoices|weekly|vendors|categories|all)$/);
      if (testMatch) {
        const report = testMatch[1];
        await send(`Running **${report}** report...`);
        try {
          if (report === "invoices" || report === "all") {
            await send(await recentInvoicesSummary(mcp));
          }
          if (report === "weekly" || report === "all") {
            await send(await weeklyInvoiceSummary(mcp));
          }
          if (report === "vendors" || report === "all") {
            await send(await vendorSummary(mcp));
          }
          if (report === "categories" || report === "all") {
            await send(await categorySummary(mcp));
          }
        } catch (err) {
          await send(`Report error: ${(err as Error).message.slice(0, 200)}`);
        }
        return;
      }

      // Health
      if (/^health(check)?$/.test(lower)) {
        await send("Running health check...");
        const data = await mcp.callToolJson<Record<string, unknown>>("marginedge_healthcheck");
        if (!data) { await send(await mcp.callToolText("marginedge_healthcheck")); return; }
        const checks = data.checks as Record<string, { status: string; message: string; durationMs?: number }>;
        let reply = `**Health: ${data.overall}**\n\n`;
        if (checks) {
          for (const [name, check] of Object.entries(checks)) {
            reply += `${check.status === "pass" ? "Pass" : "FAIL"} **${name}**: ${check.message}\n`;
          }
        }
        await send(reply);
        return;
      }

      // Invoices with optional date range
      const invoiceMatch = lower.match(/^invoices?\s+(\d{4}[\s.]\d{2}[\s.]\d{2})\s+(\d{4}[\s.]\d{2}[\s.]\d{2})$/);
      if (invoiceMatch) {
        const startDate = invoiceMatch[1].replace(/[\s.]/g, "-");
        const endDate = invoiceMatch[2].replace(/[\s.]/g, "-");
        await send(`Fetching invoices from ${startDate} to ${endDate}...`);
        const rawText = await mcp.callToolText("marginedge_list_orders", { startDate, endDate });
        await send(rawText.slice(0, 3000));
        return;
      }

      // Invoices (default: last 7 days)
      if (/^invoices?$/.test(lower)) {
        await send("Fetching recent invoices...");
        await send(await recentInvoicesSummary(mcp));
        return;
      }

      // Vendors
      if (/^vendors?$/.test(lower)) {
        await send("Fetching vendors...");
        const rawText = await mcp.callToolText("marginedge_list_vendors");
        let data: { count?: number; vendors?: Array<{ vendorName?: string }> } | null = null;
        try { data = JSON.parse(rawText); } catch { /* plain text */ }
        if (!data || !data.vendors) { await send(rawText.slice(0, 3000)); return; }
        let msg = `**Vendors (${data.count})**\n\n`;
        for (const v of data.vendors) {
          msg += `${v.vendorName}\n`;
        }
        await send(msg);
        return;
      }

      // Products
      if (/^products?$/.test(lower)) {
        await send("Fetching products...");
        const rawText = await mcp.callToolText("marginedge_list_products");
        let data: { count?: number; products?: Array<{ productName?: string; latestPrice?: number }> } | null = null;
        try { data = JSON.parse(rawText); } catch { /* plain text */ }
        if (!data || !data.products) { await send(rawText.slice(0, 3000)); return; }
        let msg = `**Products (${data.count})**\n\n`;
        for (const p of data.products.slice(0, 30)) {
          const price = p.latestPrice != null ? `$${p.latestPrice.toFixed(2)}` : "";
          msg += `**${p.productName}** ${price}\n`;
        }
        if ((data.count ?? 0) > 30) {
          msg += `\n... and ${(data.count ?? 0) - 30} more`;
        }
        await send(msg);
        return;
      }

      // Categories
      if (/^categories$/.test(lower)) {
        await send("Fetching categories...");
        await send(await categorySummary(mcp));
        return;
      }

      // Natural language fallback
      if (prompt) {
        const convKey = (activity.conversation?.id ?? "default").split(";")[0];
        const memory = getMemory(convKey);
        await memory.push({ role: "user" as const, content: text });
        const response = await prompt.send(text, { messages: memory });
        await memory.push(response);
        await send(response.content ?? "No response. Try a direct command.");
        return;
      }

      await send(`Command not recognized: "${text}". Type **help** for commands.`);
    } catch (err) {
      logToFile("CHANNEL_ERROR: " + (err as Error).message);
      await send(`Error: ${(err as Error).message.slice(0, 200)}`);
    }
  }
});

// Role resolution cache
const roleCache = new Map<string, { role: Role; expires: number }>();
const ROLE_CACHE_TTL = 5 * 60 * 1000;

async function getUserRole(userId: string): Promise<Role> {
  if (!roleConfig.adminGroupId && !roleConfig.managerGroupId) {
    return "admin";
  }

  const cached = roleCache.get(userId);
  if (cached && Date.now() < cached.expires) {
    return cached.role;
  }

  const groups: string[] = [];
  const role = resolveRole(groups, roleConfig);

  roleCache.set(userId, { role, expires: Date.now() + ROLE_CACHE_TTL });
  return role;
}

// ---- Command: help ----
app.message(/^(help|\?)$/i, async ({ send }) => {
  await send(
    "**MarginEdge Operations Bot**\n\n" +
    "**Commands:**\n" +
    "**health** : System health check\n" +
    "**invoices** : Recent invoices (last 7 days)\n" +
    "**invoices [start] [end]** : Invoices for date range\n" +
    "**vendors** : List all vendors\n" +
    "**products** : List all products\n" +
    "**categories** : List all categories\n" +
    "**status** : Authentication status\n" +
    "**capabilities** : Available API features\n\n" +
    "**Admin:**\n" +
    "**register [channel]** : Register this channel for reports\n" +
    "**channels** : List registered channels\n" +
    "**unregister [channel]** : Remove a channel registration\n\n" +
    "Or just ask me anything in plain English!"
  );
});

// ---- Command: health ----
app.message(/^health(check)?$/i, async ({ send, activity }) => {
  const role = await getUserRole(activity.from?.id ?? "");
  if (!hasPermission(role, "health")) { await send(denyMessage("health")); return; }

  await send("Running health check...");
  try {
    const data = await mcp.callToolJson<Record<string, unknown>>("marginedge_healthcheck");
    if (!data) { await send(await mcp.callToolText("marginedge_healthcheck")); return; }
    const checks = data.checks as Record<string, { status: string; message: string; durationMs?: number }>;
    const cfg = data.config as Record<string, unknown>;

    let text = `**Health: ${data.overall}**\n\n`;
    if (checks) {
      for (const [name, check] of Object.entries(checks)) {
        const icon = check.status === "pass" ? "Pass" : "FAIL";
        text += `${icon} **${name}**: ${check.message}`;
        if (check.durationMs) text += ` (${check.durationMs}ms)`;
        text += "\n";
      }
    }
    if (cfg) {
      text += `\nRestaurant configured: ${cfg.restaurantConfigured}, ID: ${cfg.restaurantId}`;
    }
    await send(text);
  } catch (err) {
    await send(`Health check failed: ${(err as Error).message}`);
  }
});

// ---- Command: invoices ----
app.message(/^invoices?(\s|$)/i, async ({ send, activity }) => {
  const role = await getUserRole(activity.from?.id ?? "");
  if (!hasPermission(role, "invoices")) { await send(denyMessage("invoices")); return; }

  await send("Fetching recent invoices...");
  try {
    await send(await recentInvoicesSummary(mcp));
  } catch (err) {
    await send(`Failed to fetch invoices: ${(err as Error).message}`);
  }
});

// ---- Command: vendors ----
app.message(/^vendors?$/i, async ({ send, activity }) => {
  const role = await getUserRole(activity.from?.id ?? "");
  if (!hasPermission(role, "vendors")) { await send(denyMessage("vendors")); return; }

  try {
    await send(await vendorSummary(mcp));
  } catch (err) {
    await send(`Failed to fetch vendors: ${(err as Error).message}`);
  }
});

// ---- Command: products ----
app.message(/^products?$/i, async ({ send, activity }) => {
  const role = await getUserRole(activity.from?.id ?? "");
  if (!hasPermission(role, "products")) { await send(denyMessage("products")); return; }

  try {
    const rawText = await mcp.callToolText("marginedge_list_products");
    let data: { count?: number; products?: Array<{ productName?: string; latestPrice?: number }> } | null = null;
    try { data = JSON.parse(rawText); } catch { /* plain text */ }
    if (!data || !data.products) { await send(rawText.slice(0, 3000)); return; }
    let msg = `**Products (${data.count})**\n\n`;
    for (const p of data.products.slice(0, 30)) {
      const price = p.latestPrice != null ? `$${p.latestPrice.toFixed(2)}` : "";
      msg += `**${p.productName}** ${price}\n`;
    }
    if ((data.count ?? 0) > 30) {
      msg += `\n... and ${(data.count ?? 0) - 30} more`;
    }
    await send(msg);
  } catch (err) {
    await send(`Failed to fetch products: ${(err as Error).message}`);
  }
});

// ---- Command: categories ----
app.message(/^categories$/i, async ({ send, activity }) => {
  const role = await getUserRole(activity.from?.id ?? "");
  if (!hasPermission(role, "categories")) { await send(denyMessage("categories")); return; }

  try {
    await send(await categorySummary(mcp));
  } catch (err) {
    await send(`Failed to fetch categories: ${(err as Error).message}`);
  }
});

// ---- Command: status ----
app.message(/^(status|auth)$/i, async ({ send, activity }) => {
  const role = await getUserRole(activity.from?.id ?? "");
  if (!hasPermission(role, "status")) { await send(denyMessage("status")); return; }

  try {
    const data = await mcp.callToolJson<Record<string, unknown>>("marginedge_auth_status");
    if (!data) { await send(await mcp.callToolText("marginedge_auth_status")); return; }
    await send(
      `**Authentication Status**\n\n` +
      `Authenticated: **${data.authenticated}**\n` +
      `API Host: ${data.apiHost}\n` +
      `Restaurant ID: ${data.configuredRestaurant}`
    );
  } catch (err) {
    await send(`Status check failed: ${(err as Error).message}`);
  }
});

// ---- Command: capabilities ----
app.message(/^capabilities$/i, async ({ send, activity }) => {
  const role = await getUserRole(activity.from?.id ?? "");
  if (!hasPermission(role, "capabilities")) { await send(denyMessage("capabilities")); return; }

  try {
    const data = await mcp.callToolJson<Record<string, unknown>>("marginedge_api_capabilities");
    await send(`**API Capabilities**\n\n\`\`\`json\n${JSON.stringify(data, null, 2).slice(0, 2000)}\n\`\`\``);
  } catch (err) {
    await send(`Failed: ${(err as Error).message}`);
  }
});

// ---- Command: register [channel] ----
app.message(/^register\s+(\S+)/i, async ({ send, activity }) => {
  const role = await getUserRole(activity.from?.id ?? "");
  if (!hasPermission(role, "register")) { await send(denyMessage("register")); return; }

  const match = activity.text?.match(/register\s+(\S+)/i);
  const channelName = match?.[1]?.toLowerCase();
  if (!channelName) {
    await send("Usage: **register [channel name]**\n\nExamples: register finance, register ops");
    return;
  }

  const conversationId = activity.conversation?.id ?? "";
  const serviceUrl = (activity as unknown as Record<string, unknown>).serviceUrl as string ?? "";
  const teamId = activity.conversation?.tenantId ?? "";
  const userName = activity.from?.name ?? activity.from?.id ?? "unknown";

  if (!conversationId) {
    await send("Could not detect conversation ID. Make sure you run this in a Teams channel.");
    return;
  }

  const reg = registerChannel(channelName, conversationId, serviceUrl, userName, teamId);

  await send(
    `**Channel Registered**\n\n` +
    `Name: **${reg.name}**\n` +
    `Conversation ID: \`${reg.conversationId}\`\n` +
    `Registered by: ${reg.registeredBy}\n\n` +
    `This channel will now receive scheduled reports targeted to **#${channelName}**.`
  );
});

// ---- Command: channels ----
app.message(/^channels$/i, async ({ send, activity }) => {
  const role = await getUserRole(activity.from?.id ?? "");
  if (!hasPermission(role, "register")) { await send(denyMessage("channels")); return; }

  const channels = getAllChannels();
  const entries = Object.entries(channels);

  if (entries.length === 0) {
    await send("No channels registered. Use **register [name]** in a channel to set it up.");
    return;
  }

  let text = `**Registered Channels (${entries.length})**\n\n`;
  for (const [name, reg] of entries) {
    text += `**${name}**: \`${reg.conversationId.slice(0, 30)}...\` (by ${reg.registeredBy})\n`;
  }
  await send(text);
});

// ---- Command: unregister [channel] ----
app.message(/^unregister\s+(\S+)/i, async ({ send, activity }) => {
  const role = await getUserRole(activity.from?.id ?? "");
  if (!hasPermission(role, "register")) { await send(denyMessage("unregister")); return; }

  const match = activity.text?.match(/unregister\s+(\S+)/i);
  const channelName = match?.[1]?.toLowerCase();
  if (!channelName) {
    await send("Usage: **unregister [channel name]**");
    return;
  }

  if (removeChannel(channelName)) {
    await send(`Channel **${channelName}** unregistered. It will no longer receive reports.`);
  } else {
    await send(`Channel **${channelName}** was not registered.`);
  }
});

// ---- Fallback: handles @mention stripping + natural language ----
app.on("message", async ({ send, activity }) => {
  const raw = activity.text ?? "";
  const text = raw.replace(/<at[^>]*>.*?<\/at>/gi, "").trim();
  log("Fallback handler. Raw:", JSON.stringify(raw).slice(0, 120), "| Stripped:", text.slice(0, 80));
  logToFile("FALLBACK: convType=" + activity.conversation?.conversationType + " raw=" + JSON.stringify(raw).slice(0, 150) + " stripped=" + text.slice(0, 80));

  if (text.length < 2) {
    await send("Type **help** to see commands, or ask me anything.");
    return;
  }

  const lower = text.toLowerCase();

  // Skip commands already handled by app.message() regex handlers
  if (
    /^(help|\?|health(check)?|invoices?(\s|$)|vendors?|products?|categories|status|auth|capabilities)$/i.test(lower)
  ) {
    return;
  }

  // register fallback for @mention in channels
  const registerMatch = lower.match(/^register\s+(\S+)$/);
  if (registerMatch) {
    const role = await getUserRole(activity.from?.id ?? "");
    if (!hasPermission(role, "register")) { await send(denyMessage("register")); return; }

    const channelName = registerMatch[1];
    const conversationId = activity.conversation?.id ?? "";
    const serviceUrl = (activity as unknown as Record<string, unknown>).serviceUrl as string ?? "";
    const teamId = activity.conversation?.tenantId ?? "";
    const userName = activity.from?.name ?? activity.from?.id ?? "unknown";

    if (!conversationId) {
      await send("Could not detect conversation ID.");
      return;
    }

    const reg = registerChannel(channelName, conversationId, serviceUrl, userName, teamId);
    await send(
      `**Channel Registered**\n\n` +
      `Name: **${reg.name}**\n` +
      `Conversation ID: \`${reg.conversationId}\`\n` +
      `Registered by: ${reg.registeredBy}\n\n` +
      `This channel will now receive scheduled reports targeted to **#${channelName}**.`
    );
    return;
  }

  // channels fallback
  if (lower === "channels") {
    const role = await getUserRole(activity.from?.id ?? "");
    if (!hasPermission(role, "register")) { await send(denyMessage("channels")); return; }

    const channels = getAllChannels();
    const entries = Object.entries(channels);
    if (entries.length === 0) {
      await send("No channels registered. Use **register [name]** in a channel to set it up.");
      return;
    }
    let msg = `**Registered Channels (${entries.length})**\n\n`;
    for (const [name, reg] of entries) {
      msg += `**${name}**: \`${reg.conversationId.slice(0, 30)}...\` (by ${reg.registeredBy})\n`;
    }
    await send(msg);
    return;
  }

  // unregister fallback
  const unregisterMatch = lower.match(/^unregister\s+(\S+)$/);
  if (unregisterMatch) {
    const role = await getUserRole(activity.from?.id ?? "");
    if (!hasPermission(role, "register")) { await send(denyMessage("unregister")); return; }

    const channelName = unregisterMatch[1];
    if (removeChannel(channelName)) {
      await send(`Channel **${channelName}** unregistered.`);
    } else {
      await send(`Channel **${channelName}** was not registered.`);
    }
    return;
  }

  // Natural language via ChatPrompt + OpenAI + MCP
  const role = await getUserRole(activity.from?.id ?? "");
  if (!hasPermission(role, "ai")) {
    await send("You don't have permission to use the AI assistant. Type **help** for available commands.");
    return;
  }

  if (!prompt) {
    await send("AI mode is not available (initialization failed). Use direct commands instead. Type **help**.");
    return;
  }

  try {
    log("AI query from", activity.from?.name ?? "unknown", ":", text.slice(0, 100));
    const convKey = (activity.conversation?.id ?? "default").split(";")[0];
    const memory = getMemory(convKey);
    await memory.push({ role: "user" as const, content: text });

    const response = await prompt.send(text, { messages: memory });
    await memory.push(response);

    const reply = response.content ?? "I wasn't able to generate a response. Try rephrasing or use a direct command.";
    await send(reply);
  } catch (err) {
    const errMsg = (err as Error).message;
    log("AI error:", errMsg);

    if (errMsg.includes("401") || errMsg.includes("auth")) {
      await send("AI service authentication error. Check the OPENAI_API_KEY configuration.");
    } else if (errMsg.includes("429") || errMsg.includes("rate")) {
      await send("AI service is rate limited. Try again in a moment, or use a direct command.");
    } else {
      await send(`AI error: ${errMsg.slice(0, 200)}\n\nTry using a direct command instead (type **help**).`);
    }
  }
});

// ---- Start ----
app.start(config.port).then(() => {
  log("MarginEdge Teams Bot v0.1.0 listening on port", config.port);
  log("AI:", config.openaiModel, "| Timezone:", config.timezone);
  log("MCP:", config.mcpServerUrl);

  startScheduler(app, mcp, config.timezone);
}).catch((err) => {
  log("Fatal:", err.message);
  process.exit(1);
});
