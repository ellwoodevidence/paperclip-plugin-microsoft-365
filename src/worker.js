// The connector's tools come from the remote MCP server; the worker only has to start.
import { definePlugin, runWorker } from "@paperclipai/plugin-sdk";

const plugin = definePlugin({
  async setup(ctx) {
    ctx.logger.info("Microsoft 365 (Ellwood) connector plugin ready");
  },
  async onHealth() {
    return { status: "ok", message: "Microsoft 365 (Ellwood) connector plugin ready" };
  },
});

export default plugin;
runWorker(plugin, import.meta.url);
