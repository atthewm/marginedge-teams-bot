/**
 * Role based access control for MarginEdge Teams Bot.
 * Maps Azure AD group membership to permission levels.
 */

export type Role = "admin" | "manager" | "staff";

export interface RoleConfig {
  adminGroupId?: string;
  managerGroupId?: string;
}

const PERMISSIONS: Record<Role, Set<string>> = {
  admin: new Set([
    "health",
    "invoices",
    "vendors",
    "products",
    "categories",
    "status",
    "capabilities",
    "register",
    "channels",
    "ai",
  ]),
  manager: new Set([
    "health",
    "invoices",
    "vendors",
    "products",
    "categories",
    "status",
    "ai",
  ]),
  staff: new Set(["health", "vendors", "products", "ai"]),
};

export function hasPermission(role: Role, action: string): boolean {
  return PERMISSIONS[role]?.has(action) ?? false;
}

export function resolveRole(
  groupIds: string[],
  config: RoleConfig
): Role {
  const memberOf = new Set(groupIds);

  if (config.adminGroupId && memberOf.has(config.adminGroupId)) {
    return "admin";
  }

  if (config.managerGroupId && memberOf.has(config.managerGroupId)) {
    return "manager";
  }

  return "staff";
}

export async function fetchUserGroups(
  graphToken: string,
  userId: string
): Promise<string[]> {
  try {
    const response = await fetch(
      `https://graph.microsoft.com/v1.0/users/${userId}/memberOf`,
      {
        headers: { Authorization: `Bearer ${graphToken}` },
      }
    );

    if (!response.ok) {
      console.error(`[RBAC] Graph API error: ${response.status}`);
      return [];
    }

    const data = (await response.json()) as {
      value?: Array<{ id: string; "@odata.type"?: string }>;
    };

    return (
      data.value
        ?.filter(
          (m) =>
            m["@odata.type"] === "#microsoft.graph.group" ||
            !m["@odata.type"]
        )
        .map((m) => m.id) ?? []
    );
  } catch (err) {
    console.error(`[RBAC] Failed to fetch groups: ${(err as Error).message}`);
    return [];
  }
}

export function denyMessage(action: string): string {
  return `You don't have permission to access **${action}** data. Contact an admin if you need access.`;
}
