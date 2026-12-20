// Paperclip plugin manifest: two connectors for Ellwood's internal Microsoft 365 MCP server, plus a
// Microsoft 365 panel (dashboard widget and page) showing where each connector's setup happens.
// - "Microsoft 365 – company account": one shared sign-in (the service account), for the agents
//   that should act as the company.
// - "Microsoft 365 – per person": ONE connection everyone signs in to with their own account, for
//   agents that act for whoever asked them. It is per_user_with_fallback, listed in the
//   organization-grant guard (core paperclip_grants.guard, pillar
//   paperclip_org:grant_guard:connections) with a credential-free sign-in anchor, so an agent working
//   for someone without their own sign-in gets nothing.
// Connections are created through Paperclip's generic connection API (sourceTemplateKey = the
// connector's slug), with the internal plain-http MCP URL and the client secret as a company-secret
// reference. The serverUrl default below only fills the gallery form, which requires https.
// Why a plugin: a connector declared by a plugin is a gallery method, so Paperclip sends neither
// its generic-connection prompt=consent nor an RFC 8707 resource to Entra; the tenant's admin
// consent then applies.
const TENANT_ID = "ced153bb-81fe-4d4a-b427-18730ee306c8";
const LOGIN = `https://login.microsoftonline.com/${TENANT_ID}/oauth2/v2.0`;
const GRAPH = "https://graph.microsoft.com";
// Only fills Paperclip's gallery form, which wants https. Ellwood's connections are created by the
// paperclip-org reconciler with the internal relay URL; the gallery isn't the way to make them.
const SERVER_URL = "https://ms365-mcp.invalid/mcp";
const SCOPES = [
  `${GRAPH}/User.Read`,
  `${GRAPH}/Files.Read.All`,
  `${GRAPH}/Sites.Read.All`,
  `${GRAPH}/Mail.Read.Shared`,
  "offline_access",
];

function connector({ slug, name, description, grantKind, label, whenToUse, guidanceMd }) {
  return {
    schemaVersion: 1,
    slug,
    name,
    description,
    categories: ["productivity"],
    branding: { logoUrl: "/brands/apps/api-key-generic.svg" },
    urlPatterns: [],
    methods: [
      {
        key: "entra",
        label,
        transport: "mcp_remote",
        auth: "oauth",
        ownershipModes: ["customer"],
        grantKinds: [grantKind],
        oauthClientSecretRequired: true,
        whenToUse,
        guidanceMd,
        riskTier: "S3",
        defaults: {
          serverUrl: SERVER_URL,
          authorizationEndpoint: `${LOGIN}/authorize`,
          tokenEndpoint: `${LOGIN}/token`,
          scopesHint: SCOPES,
        },
      },
    ],
  };
}

export default {
  id: "ellwood.microsoft-365",
  apiVersion: 1,
  version: "0.6.1",
  displayName: "Microsoft 365 (Ellwood)",
  description:
    "Connectors for Ellwood's internal Microsoft 365 MCP server, signed in through Ellwood's Entra app registration.",
  author: "Ellwood Evidence Inc.",
  categories: ["connector"],
  capabilities: ["connectors.provide", "ui.dashboardWidget.register", "ui.page.register"],
  entrypoints: { worker: "./dist/worker.js", ui: "./dist/ui" },
  ui: {
    slots: [
      {
        type: "dashboardWidget",
        id: "microsoft-365-my-account",
        displayName: "Microsoft 365",
        exportName: "MicrosoftAccountWidget",
      },
      {
        type: "page",
        id: "microsoft-365-my-account-page",
        displayName: "Microsoft 365",
        exportName: "MicrosoftAccountPage",
        routePath: "microsoft-365",
      },
    ],
  },
  apps: [
    connector({
      slug: "microsoft-365-company",
      name: "Microsoft 365 – company account",
      description:
        "Read SharePoint, OneDrive and shared mailboxes as Ellwood's Microsoft 365 service account.",
      grantKind: "organization",
      label: "Sign in with the company account",
      whenToUse: "Give agents that act for the company access to what the Microsoft 365 service account can read.",
      guidanceMd:
        "Sign in as the Microsoft 365 service account. Every agent you install this on reads as that account, limited to the read scopes below.",
    }),
    connector({
      slug: "microsoft-365-per-person",
      name: "Microsoft 365 – per person",
      description:
        "One connection where each person signs in with their own Microsoft 365 account; agents read as the person they are working for.",
      grantKind: "user",
      label: "Sign in with my account",
      whenToUse:
        "Give a shared agent access to the requester's own SharePoint, OneDrive and mail, never anyone else's.",
      guidanceMd:
        "Each person signs in with their own Microsoft 365 account. An agent working for you reads what your account can read; for someone who has not signed in, it gets nothing (there is no shared sign-in on this connection).",
    }),
  ],
};
