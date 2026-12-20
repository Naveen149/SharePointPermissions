export type AccessArea = "sharepoint" | "groups" | "teams" | "applications";
export type AccessPath = "Direct" | "Group" | "Inherited" | "Owner" | "Sharing link";

export interface AccessRecord {
  id: string;
  area: AccessArea;
  resourceName: string;
  resourceId: string;
  role: string;
  accessPath: AccessPath;
  sourceGroup?: string;
  ssoMode?: string;
  resourceUrl?: string;
  collectedOn: string;
}

export interface TenantProfile {
  id: string;
  displayName: string;
  userPrincipalName: string;
  mail?: string;
  jobTitle?: string;
  department?: string;
  officeLocation?: string;
  accountEnabled: boolean;
}

export interface AccessReport {
  tenant: {
    id: string;
    displayName: string;
    defaultDomain?: string;
  };
  user: TenantProfile;
  records: AccessRecord[];
  warnings: string[];
  collectedOn: string;
  demo: boolean;
}
