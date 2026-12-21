// Microsoft 365 plugin UI: where each connector's first-time setup happens.
// Hand-written ESM (no build step). Paperclip serves it from /_plugins/<id>/ui/ and rewrites the
// "react" and "@paperclipai/plugin-sdk/ui" imports to its own copies. It calls the board API on the
// same origin with the viewer's session; the server decides what they may do:
// - list the company's connections and find those made from this plugin's two connectors;
// - read their grants (anyone sees organization grants, plus only their own personal grant) and
//   `capabilities.canConfigure` (whether the viewer may set the connection up);
// - start the viewer's own sign-in on the per-person connection (start-authorization with
//   subjectUserId = themselves), or revoke their own personal grant.
// Company account: its first sign-in is an organization sign-in, which Paperclip's own connection
// page does ("Sign in to …"), so administrators get a link there. That page has no way to sign in
// again once set up, so administrators get "Sign in again as the service account" here: the same
// organization sign-in (POST /tools/oauth/:id/start), which replaces the shared grant's credentials
// only when Microsoft's sign-in completes. Per person: that page's button
// is ALSO an organization sign-in (POST /tools/oauth/:id/start with no asCurrentUser), which would
// share one person's account with everyone until the grant guard revokes it, so the per-person
// setup is only this panel's "Connect my Microsoft 365 account".
// It never reads tokens: grants carry status only.
import { createElement as h, useCallback, useEffect, useState } from "react";
import { useHostNavigation } from "@paperclipai/plugin-sdk/ui";

const PLUGIN_KEY = "ellwood.microsoft-365";
const hex = (s) => Array.from(new TextEncoder().encode(s), (b) => b.toString(16).padStart(2, "0")).join("");
const SLUG = (app) => `plugin-${hex(PLUGIN_KEY)}-${app}`;
const COMPANY_SLUG = SLUG("microsoft-365-company");
const PER_PERSON_SLUG = SLUG("microsoft-365-per-person");
const PAGE_PATH = "/microsoft-365";
// The account the company connection should be signed in as; Microsoft's sign-in is steered to it.
const SERVICE_ACCOUNT = "assistant@ellwoodevidence.com";

async function api(method, path, body) {
  const res = await fetch(`/api${path}`, {
    method,
    credentials: "same-origin",
    headers: body === undefined ? { Accept: "application/json" } : { Accept: "application/json", "Content-Type": "application/json" },
    body: body === undefined ? undefined : JSON.stringify(body),
  });
  const data = await res.json().catch(() => ({}));
  if (!res.ok) {
    const message = typeof data?.error === "string" ? data.error : `HTTP ${res.status}`;
    throw Object.assign(new Error(message), { status: res.status });
  }
  return data;
}

const live = (c) => !c.archivedAt && c.status !== "archived";
const fromConnector = (slug) => (c) => (c?.config?.sourceTemplateKey ?? c?.sourceTemplateKey) === slug && live(c);

async function loadState(companyId, userId, detailed) {
  const listed = await api("GET", `/companies/${encodeURIComponent(companyId)}/tools/connections`);
  const all = Array.isArray(listed) ? listed : listed?.connections ?? [];
  const company = all.filter(fromConnector(COMPANY_SLUG));
  const perPerson = all.filter(fromConnector(PER_PERSON_SLUG));
  const catalog = (id) =>
    api("GET", `/tool-connections/${encodeURIComponent(id)}/catalog`)
      .then((d) => (Array.isArray(d) ? d : d?.entries ?? d?.catalog ?? d?.tools ?? []))
      .catch(() => null);
  const details = async (connection) => {
    const [grants, tools] = await Promise.all([
      api("GET", `/tool-connections/${encodeURIComponent(connection.id)}/grants`),
      detailed ? catalog(connection.id) : null,
    ]);
    return { connection, grants, tools };
  };
  const [companyRows, personRows, agents] = await Promise.all([
    Promise.all(company.map(details)),
    Promise.all(perPerson.map(details)),
    detailed
      ? api("GET", `/companies/${encodeURIComponent(companyId)}/agents`)
          .then((d) => (Array.isArray(d) ? d : d?.agents ?? []))
          .catch(() => null)
      : null,
  ]);
  const extra = ({ connection, grants, tools }) => ({
    connection,
    tools,
    orgGrants: (grants.grants ?? []).filter((g) => g.kind === "organization" && g.status !== "revoked"),
    userGrants: (grants.grants ?? []).filter((g) => g.kind === "user" && g.status === "active"),
    members: grants.members ?? [],
    currentUserId: grants.currentUserId ?? userId,
    canConfigure: Boolean(grants.capabilities?.canConfigure),
    canSeeEveryone: Boolean(grants.capabilities?.canViewOtherPersonalIdentities),
  });
  return {
    agents,
    company: companyRows.map((row) => {
      const x = extra(row);
      const defaults = x.orgGrants.filter((g) => g.isDefault);
      return { ...x, grant: defaults.find((g) => g.status === "active") ?? defaults[0] ?? null };
    }),
    perPerson: personRows.map((row) => {
      const x = extra(row);
      const mine = (row.grants.grants ?? []).filter((g) => g.kind === "user" && g.subjectUserId === x.currentUserId && g.status !== "revoked");
      return { ...x, me: x.currentUserId, grant: mine.find((g) => g.status === "active") ?? mine[0] ?? null };
    }),
  };
}

const TONE = { ok: "#15803d", warn: "#b45309", muted: "inherit" };
const BUTTON = {
  padding: "6px 12px",
  borderRadius: 6,
  border: "1px solid currentColor",
  background: "transparent",
  cursor: "pointer",
  font: "inherit",
};
const ROW = { display: "flex", flexWrap: "wrap", alignItems: "center", gap: 12, marginTop: 6 };
const since = (g) => (g?.createdAt ? ` since ${new Date(g.createdAt).toLocaleDateString()}` : "");

function useLink(companyPrefix) {
  // The host's linkProps keeps the router's onClick (no reload), but on the dashboard it doesn't
  // add the company prefix, so the path is made absolute here first ("/PLU/…" stays unchanged).
  const nav = useHostNavigation();
  const prefix = companyPrefix ?? window.location.pathname.split("/")[1];
  return (path) => {
    const full = prefix ? `/${encodeURIComponent(prefix)}${path}` : path;
    try {
      if (nav?.linkProps) return { ...nav.linkProps(full), href: full };
    } catch {
      // fall through to a plain link
    }
    return { href: full };
  };
}

function companyStatus({ connection, grant }) {
  if (connection.firstSignInPending || connection.status === "draft")
    return { label: "Not signed in yet", tone: "warn", setup: true, first: true };
  if (grant?.status === "active") return { label: `Signed in${since(grant)}`, tone: "ok", setup: false };
  if (grant) return { label: `Needs signing in again (${grant.status})`, tone: "warn", setup: true };
  return { label: "Not signed in", tone: "warn", setup: true };
}

// Microsoft shows its account picker (prompt=select_account) with the service account filled in
// (login_hint), so an administrator's own Microsoft session isn't silently reused.
function toServiceAccount(url) {
  const u = new URL(url);
  if (u.hostname !== "login.microsoftonline.com") return url;
  if (!u.searchParams.has("prompt")) u.searchParams.set("prompt", "select_account");
  if (!u.searchParams.has("login_hint")) u.searchParams.set("login_hint", SERVICE_ACCOUNT);
  return u.toString();
}

function CompanyRow({ item, showName, link, agents, detailed, busy, setBusy, setError }) {
  const status = companyStatus(item);
  const { connection } = item;

  const signInAgain = useCallback(async () => {
    if (!window.confirm(`Sign in again as the service account (${SERVICE_ACCOUNT})? The current sign-in keeps working until Microsoft's sign-in completes.`)) return;
    setBusy(true);
    setError(null);
    try {
      // An organization sign-in (no asCurrentUser): it replaces the shared grant, not a personal one.
      const res = await api("POST", `/tools/oauth/${encodeURIComponent(connection.id)}/start`, {});
      const url = res.authorizationUrl ?? res.url;
      if (!url) throw new Error("Paperclip did not return a sign-in link.");
      // Same tab: after Microsoft's sign-in Paperclip returns to the connection's page.
      window.location.assign(toServiceAccount(url));
    } catch (err) {
      setError(err.status === 403 ? `You can't sign the company account in (${err.message}). Ask an administrator.` : err.message);
      setBusy(false);
    }
  }, [connection.id, setBusy, setError]);

  const top = h(
    "div",
    { style: ROW },
    showName ? h("strong", null, connection.name) : null,
    h("span", { style: { color: TONE[status.tone] } }, status.label),
    item.canConfigure
      ? h(
          "a",
          { ...link(`/apps/${encodeURIComponent(connection.id)}`), style: { ...BUTTON, textDecoration: "none", color: "inherit" } },
          status.first ? "Finish setup: sign in as the service account" : "Open the connection",
        )
      : null,
    item.canConfigure && !status.first
      ? h("button", { type: "button", style: BUTTON, disabled: busy, onClick: signInAgain }, "Sign in again as the service account")
      : null,
  );
  return detailed ? h("div", null, top, h(About, { item, agents, kind: "company" })) : top;
}

function PersonRow({ item, companyId, busy, setBusy, setError, reload, showName, agents, detailed }) {
  const { connection, me, grant } = item;
  const status = !grant
    ? { label: "Not connected", tone: "muted" }
    : grant.status === "active"
      ? { label: `Connected${since(grant)}`, tone: "ok" }
      : { label: `Needs attention (${grant.status})`, tone: "warn" };

  const connect = useCallback(async () => {
    setBusy(true);
    setError(null);
    try {
      const res = await api(
        "POST",
        `/companies/${encodeURIComponent(companyId)}/tools/connections/${encodeURIComponent(connection.id)}/start-authorization`,
        { subjectUserId: me },
      );
      const url = res.url ?? res.authorizationUrl;
      if (!url) throw new Error("Paperclip did not return a sign-in link.");
      // Same tab: after Microsoft's sign-in Paperclip returns to the connection's page.
      window.location.assign(url);
    } catch (err) {
      setError(err.status === 403 ? `You can't connect this account here (${err.message}). Ask an administrator.` : err.message);
      setBusy(false);
    }
  }, [companyId, connection.id, me, setBusy, setError]);

  const disconnect = useCallback(async () => {
    if (!grant || !window.confirm("Disconnect your Microsoft 365 account? Agents working for you lose access until you connect again.")) return;
    setBusy(true);
    setError(null);
    try {
      await api("DELETE", `/tool-connections/${encodeURIComponent(connection.id)}/grants/${encodeURIComponent(grant.id)}`);
      await reload();
    } catch (err) {
      setError(err.status === 403 ? `You can't disconnect here (${err.message}). Ask an administrator.` : err.message);
    } finally {
      setBusy(false);
    }
  }, [connection.id, grant, reload, setBusy, setError]);

  const top = h(
    "div",
    { style: ROW },
    showName ? h("strong", null, connection.name) : null,
    h("span", { style: { color: TONE[status.tone] } }, status.label),
    h("button", { type: "button", style: BUTTON, disabled: busy, onClick: connect }, grant ? "Reconnect" : "Connect my Microsoft 365 account"),
    grant && grant.capabilities?.canRevoke !== false
      ? h("button", { type: "button", style: BUTTON, disabled: busy, onClick: disconnect }, "Disconnect")
      : null,
  );
  return detailed ? h("div", null, top, h(About, { item, agents, kind: "person" })) : top;
}

// --- "About this connection" (the page only) ---------------------------------------------
const ABOUT = { margin: "4px 0 10px 0", padding: "8px 12px", borderLeft: "3px solid rgba(127,127,127,.35)", display: "grid", gap: 2 };
const date = (iso) => (iso ? new Date(iso).toLocaleDateString() : null);
const dateTime = (iso) => (iso ? new Date(iso).toLocaleString(undefined, { dateStyle: "medium", timeStyle: "short" }) : null);
const isAnchor = (g) =>
  g.kind === "organization" && g.status === "active" && g.isDefault === false &&
  Array.isArray(g.credentialSecretRefs) && g.credentialSecretRefs.length === 0 && g.externalCredential === null;

function who(item, userId) {
  if (!userId) return null;
  if (userId === item.currentUserId) return "you";
  return item.members.find((m) => m.userId === userId)?.name ?? null;
}

function managedLine(connection) {
  const m = connection.config?.managedBy;
  if (m?.tool === "paperclip-org")
    return `the paperclip-org spec (${m.repo ?? "?"}, entry "${m.key ?? "?"}"). Change it there: the next run puts back the URL, the sign-in settings and the agents it lists.`;
  return "by hand in Paperclip (no paperclip-org spec entry). Nothing puts its settings back.";
}

function usedBy(connection, agents) {
  const installs = connection.installs ?? [];
  if (installs.some((i) => i.targetType === "company")) return "every agent in the company";
  if (!installs.length) return "no agents yet";
  const names = installs.map((i) => agents?.find((a) => a.id === i.targetId)?.name ?? `agent ${String(i.targetId).slice(0, 8)}`);
  return names.join(", ");
}

function toolsLine(tools) {
  if (!Array.isArray(tools)) return null;
  if (!tools.length) return "none yet (they load after the first sign-in)";
  const readOnly = tools.filter((t) => t.isReadOnly && !t.isWrite && !t.isDestructive).length;
  return readOnly === tools.length ? `${tools.length}, all read-only` : `${tools.length} (${tools.length - readOnly} can change data)`;
}

function About({ item, agents, kind }) {
  const { connection } = item;
  const rows = [];
  const row = (label, value, tone) =>
    value ? rows.push(h("div", { key: label }, h("strong", null, `${label}: `), h("span", { style: tone ? { color: TONE[tone] } : null }, value))) : null;
  if (kind === "company") {
    row("What it is", "one shared Microsoft 365 sign-in. Every agent it's installed on reads SharePoint, OneDrive and mail, and sends Teams chat and channel messages to staff, as the account signed in here, which should be the Microsoft 365 service account; the requester's own permissions don't apply. Each Teams message waits for approval in Paperclip.");
    // Paperclip makes an active default grant with the connection, before anyone signs in, so
    // "signed in" follows companyStatus (firstSignInPending / draft), not the grant alone.
    const signedIn = !companyStatus(item).setup;
    row("Signed in", signedIn
      ? `${dateTime(item.grant?.updatedAt) ?? "yes"} (Paperclip doesn't record which Microsoft account)`
      : "not yet", signedIn ? null : "warn");
  } else {
    row("What it is", "one connection each person signs in to with their own Microsoft 365 account. An agent working for someone reads only what that person's account can read; for someone who hasn't signed in, it gets nothing.");
    const shared = item.orgGrants.filter((g) => !isAnchor(g));
    row("Shared fallback", shared.length
      ? "a shared sign-in exists: people without their own fall back to it until the grant guard revokes it"
      : "none: nobody falls back to someone else's account", shared.length ? "warn" : "ok");
    row("First sign-ins", item.orgGrants.some(isAnchor)
      ? "open to every member (a sign-in anchor, holding no account, is in place)"
      : "only administrators can make one (no sign-in anchor)", item.orgGrants.some(isAnchor) ? null : "warn");
    if (item.canSeeEveryone) row("People connected", String(item.userGrants.length));
  }
  row("Managed", managedLine(connection));
  row("Used by", usedBy(connection, agents));
  row("Tools", toolsLine(item.tools));
  row("Server", connection.config?.url ?? null);
  const by = who(item, connection.createdByUserId);
  row("Created", `${date(connection.createdAt) ?? "?"}${by ? ` by ${by}` : ""}`);
  return h("div", { style: ABOUT }, ...rows);
}

const HEADING = { margin: "10px 0 0", fontSize: 14 };
const NOTE = { margin: 0, opacity: 0.8 };

function MicrosoftPanel({ context, compact }) {
  const companyId = context?.companyId ?? null;
  const userId = context?.userId ?? null;
  const link = useLink(context?.companyPrefix ?? null);
  const [state, setState] = useState(null);
  const [error, setError] = useState(null);
  const [busy, setBusy] = useState(false);

  const reload = useCallback(async () => {
    if (!companyId) return;
    try {
      setState(await loadState(companyId, userId, !compact));
    } catch (err) {
      setError(err.message);
      setState({ company: [], perPerson: [], agents: null });
    }
  }, [companyId, userId, compact]);

  useEffect(() => {
    reload();
    // The company sign-in finishes in a pop-up on the connection's page; refresh on return.
    window.addEventListener("focus", reload);
    return () => window.removeEventListener("focus", reload);
  }, [reload]);

  if (!companyId) return h("p", null, "Open a company to set up Microsoft 365.");
  if (state === null) return h("p", null, "Checking the Microsoft 365 connections…");

  const anyAdmin = state.company.some((c) => c.canConfigure);
  const companyBody = state.company.length
    ? [
        ...state.company.map((item) =>
          h(CompanyRow, {
            key: item.connection.id,
            item,
            link,
            showName: !compact || state.company.length > 1,
            agents: state.agents,
            detailed: !compact,
            busy,
            setBusy,
            setError,
          }),
        ),
        anyAdmin && (!compact || state.company.some((c) => companyStatus(c).setup))
          ? h(
              "p",
              { key: "hint", style: NOTE },
              `Sign in as the Microsoft 365 service account (${SERVICE_ACCOUNT}). If Microsoft offers your own account, choose "Use another account", or use a private window so your own Microsoft session isn't reused.`,
            )
          : null,
      ]
    : [h("p", { key: "none", style: NOTE }, "Not set up in this company yet. An administrator creates it.")];

  const personBody = state.perPerson.length
    ? state.perPerson.map((item) =>
        h(PersonRow, {
          key: item.connection.id,
          item,
          companyId,
          busy,
          setBusy,
          setError,
          reload,
          showName: !compact || state.perPerson.length > 1,
          agents: state.agents,
          detailed: !compact,
        }),
      )
    : [h("p", { key: "none", style: NOTE }, "Per-person access isn't set up in this company yet.")];

  return h(
    "section",
    { "data-plugin": PLUGIN_KEY, style: { display: "grid", gap: 4, fontSize: 14, lineHeight: 1.45 } },
    h("strong", null, "Microsoft 365"),
    h("h4", { style: HEADING }, "My account"),
    h(
      "p",
      { style: NOTE },
      "Agents working for you read SharePoint, OneDrive and mail as you, and only what your own account can read. Without your sign-in they get nothing.",
    ),
    ...personBody,
    h("h4", { style: HEADING }, "Company account"),
    h("p", { style: NOTE }, "One shared sign-in, the Microsoft 365 service account, for the agents that act for the company: they read as it and message staff in Teams as it."),
    ...companyBody,
    error ? h("p", { role: "alert", style: { margin: 0, color: "#b91c1c" } }, error) : null,
    compact ? h("a", { ...link(PAGE_PATH), style: { marginTop: 8 } }, "Open the Microsoft 365 page") : null,
  );
}

export function MicrosoftAccountWidget(props) {
  return h(MicrosoftPanel, { ...props, compact: true });
}

export function MicrosoftAccountPage(props) {
  return h("div", { style: { maxWidth: 760, padding: 24 } }, h(MicrosoftPanel, props));
}
