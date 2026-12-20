import type { AccessReport } from "./types";

export class AccessReportError extends Error {
  constructor(message: string, public readonly status?: number) {
    super(message);
    this.name = "AccessReportError";
  }
}

const demoEnabled = import.meta.env.VITE_DEMO_MODE !== "false";

export async function loadAccessReport(profile: string, signal?: AbortSignal): Promise<AccessReport> {
  if (demoEnabled) {
    await new Promise((resolve) => window.setTimeout(resolve, 650));
    return createDemoReport(profile);
  }

  const response = await fetch(
    `/api/tenant/access-report?profile=${encodeURIComponent(profile)}`,
    {
      credentials: "include",
      headers: { Accept: "application/json" },
      signal,
    },
  );

  if (!response.ok) {
    const messages: Record<number, string> = {
      401: "Sign in as an authorized administrator.",
      403: "You do not have permission to generate tenant access reports.",
      404: "No user profile was found in this tenant.",
      409: "More than one profile matched. Search using the exact UPN.",
    };

    throw new AccessReportError(
      messages[response.status] ?? "The access report could not be generated.",
      response.status,
    );
  }

  return response.json() as Promise<AccessReport>;
}

function createDemoReport(profile: string): AccessReport {
  const collectedOn = new Date().toISOString();
  const displayName = profile.includes("@")
    ? profile.split("@")[0].replace(/[._-]/g, " ").replace(/\b\w/g, (letter) => letter.toUpperCase())
    : profile;
  const userPrincipalName = profile.includes("@") ? profile : `${profile.toLowerCase().replace(/\s+/g, ".")}@contoso.com`;

  return {
    tenant: {
      id: "00000000-0000-0000-0000-000000000000",
      displayName: "Contoso Manufacturing",
      defaultDomain: "contoso.com",
    },
    user: {
      id: "demo-user-id",
      displayName,
      userPrincipalName,
      mail: userPrincipalName,
      jobTitle: "Operations Program Manager",
      department: "Operations",
      officeLocation: "London",
      accountEnabled: true,
    },
    records: [
      {
        id: "sharepoint-operations-hub",
        area: "sharepoint",
        resourceName: "Operations Hub",
        resourceId: "site-operations-hub",
        role: "Member",
        accessPath: "Group",
        sourceGroup: "Operations Project Members",
        resourceUrl: "#",
        collectedOn,
      },
      {
        id: "sharepoint-executive-reports",
        area: "sharepoint",
        resourceName: "Executive Reports",
        resourceId: "site-executive-reports",
        role: "Read",
        accessPath: "Sharing link",
        collectedOn,
      },
      {
        id: "group-operations-project-members",
        area: "groups",
        resourceName: "Operations Project Members",
        resourceId: "group-operations-project-members",
        role: "Member",
        accessPath: "Direct",
        collectedOn,
      },
      {
        id: "group-department-leads",
        area: "groups",
        resourceName: "Department Leads",
        resourceId: "group-department-leads",
        role: "Member",
        accessPath: "Group",
        sourceGroup: "Global Operations Leads",
        collectedOn,
      },
      {
        id: "team-transformation",
        area: "teams",
        resourceName: "Transformation Office",
        resourceId: "team-transformation",
        role: "Owner",
        accessPath: "Owner",
        collectedOn,
      },
      {
        id: "team-operations",
        area: "teams",
        resourceName: "Operations Weekly",
        resourceId: "team-operations",
        role: "Member",
        accessPath: "Direct",
        collectedOn,
      },
      {
        id: "application-salesforce",
        area: "applications",
        resourceName: "Salesforce",
        resourceId: "app-salesforce",
        role: "User",
        accessPath: "Group",
        sourceGroup: "Operations Project Members",
        ssoMode: "SAML",
        collectedOn,
      },
      {
        id: "application-service-desk",
        area: "applications",
        resourceName: "Service Desk Portal",
        resourceId: "app-service-desk",
        role: "Employee",
        accessPath: "Direct",
        ssoMode: "OIDC",
        collectedOn,
      },
    ],
    warnings: [
      "Demo mode is enabled. Connect an authorized report API before using this data for an audit.",
    ],
    collectedOn,
    demo: true,
  };
}
