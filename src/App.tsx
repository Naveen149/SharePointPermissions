import { useRef, useState, type FormEvent, type ReactNode } from "react";
import {
  AppWindow,
  ArrowUpRight,
  Building2,
  Check,
  Download,
  FileSearch,
  Group,
  LoaderCircle,
  Search,
  ShieldAlert,
  Users,
  X,
} from "lucide-react";
import { AccessReportError, loadAccessReport } from "./api";
import type { AccessArea, AccessRecord, AccessReport } from "./types";

type AreaFilter = AccessArea | "all";

const areaLabels: Record<AccessArea, string> = {
  sharepoint: "SharePoint",
  groups: "Groups",
  teams: "Teams",
  applications: "Applications",
};

const areaIcons = {
  sharepoint: FileSearch,
  groups: Group,
  teams: Users,
  applications: AppWindow,
};

const filters: AreaFilter[] = ["all", "sharepoint", "groups", "teams", "applications"];

function App() {
  const [profile, setProfile] = useState("");
  const [report, setReport] = useState<AccessReport | null>(null);
  const [filter, setFilter] = useState<AreaFilter>("all");
  const [selectedRecord, setSelectedRecord] = useState<AccessRecord | null>(null);
  const [isLoading, setIsLoading] = useState(false);
  const [error, setError] = useState("");
  const controllerRef = useRef<AbortController | null>(null);

  const visibleRecords = report?.records.filter(
    (record) => filter === "all" || record.area === filter,
  ) ?? [];

  async function handleSearch(event: FormEvent<HTMLFormElement>) {
    event.preventDefault();
    const selectedProfile = profile.trim();
    if (!selectedProfile) return;

    controllerRef.current?.abort();
    const controller = new AbortController();
    controllerRef.current = controller;
    setIsLoading(true);
    setError("");
    setReport(null);
    setSelectedRecord(null);
    setFilter("all");

    try {
      setReport(await loadAccessReport(selectedProfile, controller.signal));
    } catch (requestError) {
      if (requestError instanceof DOMException && requestError.name === "AbortError") return;
      setError(requestError instanceof AccessReportError
        ? requestError.message
        : "The access report could not be generated. Check the backend connection and try again.");
    } finally {
      if (controllerRef.current === controller) setIsLoading(false);
    }
  }

  function exportCsv() {
    if (!report) return;

    const headings = ["User UPN", "Area", "Resource", "Role", "Access Path", "Source Group", "SSO Mode", "Resource ID", "Collected On"];
    const rows = report.records.map((record) => [
      report.user.userPrincipalName,
      record.area,
      record.resourceName,
      record.role,
      record.accessPath,
      record.sourceGroup ?? "",
      record.ssoMode ?? "",
      record.resourceId,
      record.collectedOn,
    ]);
    const csv = [headings, ...rows]
      .map((row) => row.map((value) => `"${value.replaceAll('"', '""')}"`).join(","))
      .join("\n");
    const url = URL.createObjectURL(new Blob([csv], { type: "text/csv;charset=utf-8" }));
    const link = document.createElement("a");
    link.href = url;
    link.download = `${report.user.userPrincipalName.replace(/[^a-z0-9@._-]/gi, "_")}-access-report.csv`;
    link.click();
    URL.revokeObjectURL(url);
  }

  return (
    <div className="app-shell">
      <header className="topbar">
        <a className="brand" href="/" aria-label="Tenant Access Report home">
          <span className="brand-mark"><ShieldAlert size={22} /></span>
          <span>Tenant Access</span>
        </a>
        <div className="tenant-context">
          <Building2 size={17} />
          <span>{report?.tenant.displayName ?? "Microsoft 365 tenant"}</span>
        </div>
      </header>

      <main>
        <section className="search-hero">
          <div className="search-copy">
            <p className="eyebrow">Unified permission audit</p>
            <h1>One user. Every access path.</h1>
            <p>Search the tenant by UPN, email, or display name to collect access across Microsoft 365.</p>
          </div>

          <form className="profile-search" onSubmit={handleSearch}>
            <label htmlFor="profile">Find a user profile</label>
            <div className="search-control">
              <Search size={20} aria-hidden="true" />
              <input
                id="profile"
                type="search"
                value={profile}
                onChange={(event) => setProfile(event.target.value)}
                placeholder="Enter UPN, email, or name"
                autoComplete="off"
                required
                disabled={isLoading}
              />
              <button className="primary-button" type="submit" disabled={isLoading || !profile.trim()}>
                {isLoading ? <LoaderCircle className="spinner" size={18} /> : <ArrowUpRight size={18} />}
                <span>{isLoading ? "Generating" : "Generate report"}</span>
              </button>
            </div>
            <p className="search-hint">Searches the currently authenticated tenant only.</p>
          </form>
        </section>

        {error && (
          <section className="message error-message" role="alert">
            <ShieldAlert size={19} />
            <div><strong>Report not generated</strong><p>{error}</p></div>
          </section>
        )}

        {isLoading && (
          <section className="loading-state" aria-live="polite">
            <div className="scan-line" />
            <LoaderCircle className="spinner" size={28} />
            <h2>Building the access map</h2>
            <p>Resolving the profile and collecting SharePoint, group, Teams, and application access.</p>
          </section>
        )}

        {!report && !isLoading && !error && (
          <section className="empty-state">
            <div className="empty-graphic" aria-hidden="true">
              <span><Search size={24} /></span><i /><i /><i /><i />
            </div>
            <h2>Start with a user</h2>
            <p>The report will show direct, inherited, group-based, and sharing-link access in one view.</p>
            <div className="coverage-list" aria-label="Report coverage">
              <span>SharePoint</span><span>Groups</span><span>Teams</span><span>Applications + SSO</span>
            </div>
          </section>
        )}

        {report && (
          <section className="report" aria-label={`Access report for ${report.user.displayName}`}>
            {report.warnings.length > 0 && (
              <div className="warning-banner" role="status">
                <ShieldAlert size={19} />
                <div>
                  <strong>{report.demo ? "Demo report" : "Partial report"}</strong>
                  {report.warnings.map((warning) => <p key={warning}>{warning}</p>)}
                </div>
              </div>
            )}

            <div className="user-overview">
              <div className="user-identity">
                <div className="avatar" aria-hidden="true">
                  {report.user.displayName.split(" ").map((part) => part[0]).slice(0, 2).join("").toUpperCase()}
                </div>
                <div>
                  <p className="eyebrow">Tenant profile</p>
                  <h2>{report.user.displayName}</h2>
                  <p className="upn">{report.user.userPrincipalName}</p>
                  <div className="profile-meta">
                    {report.user.jobTitle && <span>{report.user.jobTitle}</span>}
                    {report.user.department && <span>{report.user.department}</span>}
                    {report.user.officeLocation && <span>{report.user.officeLocation}</span>}
                  </div>
                </div>
              </div>
              <div className="account-status">
                <Check size={15} />
                {report.user.accountEnabled ? "Account active" : "Account disabled"}
              </div>
            </div>

            <div className="metrics" aria-label="Access summary">
              <Metric label="Total access" value={report.records.length} icon={<FileSearch size={19} />} />
              <Metric label="SharePoint" value={countArea(report, "sharepoint")} icon={<FileSearch size={19} />} />
              <Metric label="Teams and groups" value={countArea(report, "teams") + countArea(report, "groups")} icon={<Users size={19} />} />
              <Metric label="Applications" value={countArea(report, "applications")} icon={<AppWindow size={19} />} />
            </div>

            <section className="results-panel">
              <div className="results-toolbar">
                <div className="tabs" role="tablist" aria-label="Filter access area">
                  {filters.map((item) => (
                    <button
                      key={item}
                      type="button"
                      role="tab"
                      aria-selected={filter === item}
                      onClick={() => setFilter(item)}
                    >
                      {item === "all" ? "All access" : areaLabels[item]}
                    </button>
                  ))}
                </div>
                <button className="secondary-button" type="button" onClick={exportCsv}>
                  <Download size={17} /> Export CSV
                </button>
              </div>

              <div className="results-heading">
                <div><h3>Access inventory</h3><p>{visibleRecords.length} records in the current view</p></div>
                <p>Collected {formatDate(report.collectedOn)}</p>
              </div>

              {visibleRecords.length > 0 ? (
                <div className="table-wrap">
                  <table>
                    <thead><tr><th>Resource</th><th>Area</th><th>Role</th><th>Access path</th><th>Source</th></tr></thead>
                    <tbody>
                      {visibleRecords.map((record) => {
                        const AreaIcon = areaIcons[record.area];
                        return (
                          <tr key={record.id} onClick={() => setSelectedRecord(record)}>
                            <td data-label="Resource">
                              <div className={`resource-icon ${record.area}`}><AreaIcon size={18} /></div>
                              <div><strong>{record.resourceName}</strong><span>{record.ssoMode ? `SSO: ${record.ssoMode}` : record.resourceId}</span></div>
                            </td>
                            <td data-label="Area"><span className={`area-pill ${record.area}`}>{areaLabels[record.area]}</span></td>
                            <td data-label="Role">{record.role}</td>
                            <td data-label="Access path">{record.accessPath}</td>
                            <td data-label="Source">{record.sourceGroup ?? "Assigned directly"}</td>
                          </tr>
                        );
                      })}
                    </tbody>
                  </table>
                </div>
              ) : (
                <div className="no-results"><FileSearch size={24} /><h4>No access in this area</h4><p>Choose another tab to continue reviewing the report.</p></div>
              )}
            </section>
          </section>
        )}
      </main>

      {selectedRecord && (
        <div className="drawer-backdrop" onClick={() => setSelectedRecord(null)}>
          <aside
            className="drawer"
            role="dialog"
            aria-modal="true"
            aria-labelledby="record-title"
            onClick={(event) => event.stopPropagation()}
          >
            <button className="icon-button" type="button" aria-label="Close details" onClick={() => setSelectedRecord(null)}><X size={20} /></button>
            <p className="eyebrow">{areaLabels[selectedRecord.area]} access</p>
            <h2 id="record-title">{selectedRecord.resourceName}</h2>
            <dl>
              <Detail label="Role" value={selectedRecord.role} />
              <Detail label="Access path" value={selectedRecord.accessPath} />
              <Detail label="Source group" value={selectedRecord.sourceGroup ?? "None"} />
              <Detail label="SSO mode" value={selectedRecord.ssoMode ?? "Not applicable"} />
              <Detail label="Resource ID" value={selectedRecord.resourceId} />
              <Detail label="Collected" value={formatDate(selectedRecord.collectedOn)} />
            </dl>
            {selectedRecord.resourceUrl && selectedRecord.resourceUrl !== "#" && (
              <a className="primary-link" href={selectedRecord.resourceUrl} target="_blank" rel="noreferrer">
                Open resource <ArrowUpRight size={17} />
              </a>
            )}
          </aside>
        </div>
      )}
    </div>
  );
}

function Metric({ label, value, icon }: { label: string; value: number; icon: ReactNode }) {
  return <article className="metric"><span>{icon}</span><div><strong>{value}</strong><p>{label}</p></div></article>;
}

function Detail({ label, value }: { label: string; value: string }) {
  return <div><dt>{label}</dt><dd>{value}</dd></div>;
}

function countArea(report: AccessReport, area: AccessArea) {
  return report.records.filter((record) => record.area === area).length;
}

function formatDate(value: string) {
  return new Intl.DateTimeFormat(undefined, { dateStyle: "medium", timeStyle: "short" }).format(new Date(value));
}

export default App;
