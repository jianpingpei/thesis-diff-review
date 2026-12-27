import { randomBytes } from "node:crypto";
import { once } from "node:events";
import { readFile } from "node:fs/promises";
import { createServer, type ServerResponse } from "node:http";
import path from "node:path";
import type { CallToolResult } from "@modelcontextprotocol/sdk/types.js";

type PanelCall = (args: Record<string, unknown>) => Promise<CallToolResult>;
type Ticket = { dir: string; round: number; expires: number };

// A browser link grants access to one review round, never to the MCP transport.
export function createLocalReview(
  htmlPath: string,
  actions: Map<string, PanelCall>,
  inOrder: <T>(action: () => Promise<T>) => Promise<T>
) {
  const tickets = new Map<string, Ticket>();
  let origin = "";
  let listening: Promise<unknown> | undefined;

  function reject(res: ServerResponse, status: number) {
    res.writeHead(status).end();
  }

  const http = createServer(async (req, res) => {
    res.setHeader("Cache-Control", "no-store");
    res.setHeader("Referrer-Policy", "no-referrer");
    res.setHeader("X-Content-Type-Options", "nosniff");
    if ("http://" + req.headers.host !== origin) return reject(res, 403);
    try {
      if (req.method === "GET" && req.url === "/") {
        const html = await readFile(htmlPath);
        res.setHeader("Content-Security-Policy",
          "default-src 'none'; script-src 'unsafe-inline'; style-src 'unsafe-inline'; img-src data:; font-src data:; connect-src 'self'; frame-ancestors 'none'; base-uri 'none'");
        res.writeHead(200, { "Content-Type": "text/html; charset=utf-8" }).end(html);
        return;
      }
      if (req.method !== "POST" || req.url !== "/panel") return reject(res, 404);
      if (req.headers.origin !== origin || req.headers["content-type"] !== "application/json") return reject(res, 403);
      const token = req.headers["x-review-token"];
      if (typeof token !== "string") return reject(res, 403);
      const ticket = tickets.get(token);
      if (!ticket || ticket.expires <= Date.now()) return reject(res, 403);

      let body = "";
      req.setEncoding("utf8");
      for await (const chunk of req) {
        body += chunk;
        if (body.length > 65536) return reject(res, 413);
      }
      const { name, arguments: args = {} } = JSON.parse(body);
      const action = actions.get(name);
      if (!action || (args.session_dir && args.session_dir !== ticket.dir)) return reject(res, 403);
      const run = async () => {
        // Recheck after queued writes, including sync, apply-reverts and finalize.
        if (tickets.get(token) !== ticket) return reject(res, 409);
        const session = JSON.parse(await readFile(path.join(ticket.dir, "session.json"), "utf8"));
        if (session.round !== ticket.round) return reject(res, 409);
        const result = await action({ ...args, session_dir: ticket.dir, only_pending: true });
        res.writeHead(200, { "Content-Type": "application/json" })
          .end(JSON.stringify({ isError: result.isError, structuredContent: result.structuredContent }));
      };
      if (name === "app_get_media") await run();
      else await inOrder(run);
    } catch {
      reject(res, 400);
    }
  });

  function revoke(dir: string) {
    for (const [token, entry] of tickets) {
      if (entry.dir === dir || entry.expires <= Date.now()) tickets.delete(token);
    }
  }

  async function open(dir: string, round: number) {
    if (!listening) {
      http.listen(0, "127.0.0.1").unref();
      listening = once(http, "listening");
    }
    await listening;
    const address = http.address();
    if (!address || typeof address === "string") throw new Error("本机审阅服务启动失败");
    origin = "http://127.0.0.1:" + address.port;
    revoke(dir);
    const token = randomBytes(24).toString("hex");
    tickets.set(token, { dir, round, expires: Date.now() + 12 * 60 * 60 * 1000 });
    return origin + "/#" + token;
  }

  return { open, revoke };
}
