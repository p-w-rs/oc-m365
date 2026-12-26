// oc-m365 in OpenCode Desktop: the Microsoft 365 tab of Settings › Accounts (the page itself is shared; see accounts.ts).
import plugin from "@opencode/plugin"
import { setupAccounts } from "./accounts"

export default plugin.defineWindow(ctx => {
  setupAccounts(ctx, { service: "m365", rpcId: "oc-m365.admin", title: "Microsoft 365", icon: "user" })
})
