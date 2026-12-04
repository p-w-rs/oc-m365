// oc-m365 in the OpenCode TUI: /m365 opens what Settings > Microsoft 365 shows in OpenCode Desktop:
// accounts, sign-in in the browser or with a code, tenant and access, permissions, export and
// import.
import { accountItems, accountSummary, define, newAccountItem, submenu, type Admin } from "./tui-admin.js"
import { inherited, M365Rpc, type StateView } from "./rpc.js"

const LABELS: Record<string, string> = { read: "read", write: "change (drafts, edits)", send: "send / share (others see it)", delete: "delete", admin: "admin", manage: "edit account", remove: "remove account" }
const GROUPS: Record<string, readonly string[]> = {
  Mail: ["mail-read", "mail-write", "mail-send", "mail-delete"],
  Calendar: ["calendar-read", "calendar-write", "calendar-send", "calendar-delete"],
  "Teams & chat": ["chat-read", "chat-write", "chat-send", "chat-delete", "chat-admin"],
  "OneDrive & SharePoint": ["files-read", "files-write", "files-send", "files-delete"],
  "People & directory": ["directory-read", "directory-admin"],
  Other: ["other-read", "other-write", "other-send", "other-delete", "other-admin"],
  Account: ["manage", "remove"],
}
const labels = Object.fromEntries(Object.values(GROUPS).flat().map(capability => [capability, LABELS[capability.replace(/^(mail|calendar|chat|files|directory|other)-/, "")] ?? capability]))

export default define<StateView>({
  id: "oc-m365.tui",
  title: "Microsoft 365",
  slash: "m365",
  aliases: ["outlook", "teams"],
  description: "Outlook, Teams, OneDrive and SharePoint: sign-in, access, permissions",
  rpc: M365Rpc,
  bundle: true,
  menu: state => [
    ...state.accounts.map(account => submenu(account.id, accountSummary(account, account.tenant, account.unread !== undefined && `${account.unread} unread`), "Accounts", () => accountItems(account, {
      signIn: account.auth !== "device", device: true,
      setDefault: true, permissions: { groups: GROUPS, labels }, inherited,
      extra: [
        ...(account.adminRequest && !account.signedIn ? [{
          title: "Approval required? The request for IT", description: "if Microsoft says the organization must approve",
          run: (a: Admin) => a.alert("Request for IT", account.adminRequest),
        }] : []),
        {
          title: "Tenant, email and access…", description: account.tenant,
          run: async (a: Admin) => {
            const input = await a.form("updateAccount", account.id, { id: account.id }, { tenant: "tenant (contoso.com)", preset: "access (full, read or custom)" })
            if (input) await a.try("updateAccount", input, "Saved")
          },
        },
      ],
    }))),
    newAccountItem({ tenant: "tenant (your organization's domain)", email: "email", auth: "sign-in (browser or device)", preset: "access (full, read or custom)" }),
  ],
})
