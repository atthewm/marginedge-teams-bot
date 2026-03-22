/**
 * Report generators for MarginEdge data.
 * Each function calls MCP tools and formats the result as a Teams markdown message.
 */

import type { MarginEdgeMcpClient } from "../mcp/client.js";

/**
 * Recent invoices summary: shows invoices from the last 7 days.
 */
export async function recentInvoicesSummary(mcp: MarginEdgeMcpClient): Promise<string> {
  const today = new Date();
  const weekAgo = new Date(today);
  weekAgo.setDate(weekAgo.getDate() - 7);

  const startDate = formatDate(weekAgo);
  const endDate = formatDate(today);

  try {
    const raw = await mcp.callToolText("marginedge_list_orders", {
      startDate,
      endDate,
    });

    let data: {
      count?: number;
      totalValue?: number;
      orders?: Array<{
        vendorName?: string;
        orderTotal?: number;
        invoiceDate?: string;
        invoiceNumber?: string;
        status?: string;
      }>;
    } | null = null;

    try { data = JSON.parse(raw); } catch { /* plain text */ }

    if (!data || !data.orders || data.orders.length === 0) {
      return `**Invoice Summary (${startDate} to ${endDate})**\n\nNo invoices found for this period.`;
    }

    let msg = `**Invoice Summary (${startDate} to ${endDate})**\n\n`;
    msg += `Total invoices: **${data.count}**\n`;
    msg += `Total value: **$${(data.totalValue ?? 0).toFixed(2)}**\n\n`;

    // Group by vendor
    const byVendor = new Map<string, { count: number; total: number }>();
    for (const o of data.orders) {
      const vendor = o.vendorName ?? "Unknown";
      const existing = byVendor.get(vendor) ?? { count: 0, total: 0 };
      existing.count++;
      existing.total += o.orderTotal ?? 0;
      byVendor.set(vendor, existing);
    }

    const sorted = [...byVendor.entries()].sort((a, b) => b[1].total - a[1].total);

    msg += `**By Vendor:**\n`;
    for (const [vendor, stats] of sorted.slice(0, 10)) {
      msg += `**${vendor}**: $${stats.total.toFixed(2)} (${stats.count} invoice${stats.count === 1 ? "" : "s"})\n`;
    }

    return msg;
  } catch (err) {
    return `**Invoice Summary**: Error: ${(err as Error).message.slice(0, 200)}`;
  }
}

/**
 * Weekly invoice summary: shows invoices from the last 7 days with status breakdown.
 */
export async function weeklyInvoiceSummary(mcp: MarginEdgeMcpClient): Promise<string> {
  const today = new Date();
  const weekAgo = new Date(today);
  weekAgo.setDate(weekAgo.getDate() - 7);

  const startDate = formatDate(weekAgo);
  const endDate = formatDate(today);

  try {
    const raw = await mcp.callToolText("marginedge_list_orders", {
      startDate,
      endDate,
    });

    let data: {
      count?: number;
      totalValue?: number;
      orders?: Array<{
        vendorName?: string;
        orderTotal?: number;
        status?: string;
        invoiceDate?: string;
      }>;
    } | null = null;

    try { data = JSON.parse(raw); } catch { /* plain text */ }

    if (!data || !data.orders || data.orders.length === 0) {
      return `**Weekly Invoice Report (${startDate} to ${endDate})**\n\nNo invoices this week.`;
    }

    let msg = `**Weekly Invoice Report (${startDate} to ${endDate})**\n\n`;
    msg += `Total: **${data.count}** invoices, **$${(data.totalValue ?? 0).toFixed(2)}**\n\n`;

    // Status breakdown
    const byStatus = new Map<string, number>();
    for (const o of data.orders) {
      const status = o.status ?? "Unknown";
      byStatus.set(status, (byStatus.get(status) ?? 0) + 1);
    }

    msg += `**By Status:**\n`;
    for (const [status, count] of byStatus.entries()) {
      msg += `${status}: **${count}**\n`;
    }

    return msg;
  } catch (err) {
    return `**Weekly Invoice Report**: Error: ${(err as Error).message.slice(0, 200)}`;
  }
}

/**
 * Vendor summary: lists all vendors with recent invoice activity.
 */
export async function vendorSummary(mcp: MarginEdgeMcpClient): Promise<string> {
  try {
    const raw = await mcp.callToolText("marginedge_list_vendors");

    let data: {
      count?: number;
      vendors?: Array<{
        vendorName?: string;
        vendorId?: string;
        vendorAccounts?: Array<{ vendorAccountNumber: string }>;
      }>;
    } | null = null;

    try { data = JSON.parse(raw); } catch { /* plain text */ }

    if (!data || !data.vendors || data.vendors.length === 0) {
      return "**Vendor Summary**\n\nNo vendors found.";
    }

    let msg = `**Vendor Summary (${data.count} vendors)**\n\n`;

    for (const v of data.vendors) {
      const acct = v.vendorAccounts?.[0]?.vendorAccountNumber;
      msg += `**${v.vendorName}**`;
      if (acct) msg += ` (Acct: ${acct})`;
      msg += "\n";
    }

    return msg;
  } catch (err) {
    return `**Vendor Summary**: Error: ${(err as Error).message.slice(0, 200)}`;
  }
}

/**
 * Category summary: lists all product categories.
 */
export async function categorySummary(mcp: MarginEdgeMcpClient): Promise<string> {
  try {
    const raw = await mcp.callToolText("marginedge_list_categories");

    let data: {
      count?: number;
      categories?: Array<{
        categoryName?: string;
        categoryType?: string;
        accountingCode?: number;
      }>;
    } | null = null;

    try { data = JSON.parse(raw); } catch { /* plain text */ }

    if (!data || !data.categories || data.categories.length === 0) {
      return "**Category Summary**\n\nNo categories found.";
    }

    let msg = `**Categories (${data.count})**\n\n`;

    // Group by type
    const byType = new Map<string, string[]>();
    for (const c of data.categories) {
      const type = c.categoryType ?? "Other";
      const existing = byType.get(type) ?? [];
      existing.push(c.categoryName ?? "Unknown");
      byType.set(type, existing);
    }

    for (const [type, names] of byType.entries()) {
      msg += `**${type}** (${names.length}): ${names.join(", ")}\n`;
    }

    return msg;
  } catch (err) {
    return `**Category Summary**: Error: ${(err as Error).message.slice(0, 200)}`;
  }
}

function formatDate(d: Date): string {
  const y = d.getFullYear();
  const m = String(d.getMonth() + 1).padStart(2, "0");
  const day = String(d.getDate()).padStart(2, "0");
  return `${y}-${m}-${day}`;
}
