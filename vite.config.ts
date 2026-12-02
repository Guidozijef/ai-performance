import { defineConfig } from "vite";
import vue from "@vitejs/plugin-vue";
import { IncomingMessage, ServerResponse, request as httpRequest } from "http";
import { request as httpsRequest } from "https";

/** 代理允许的目标协议白名单，防止 SSRF 利用非 HTTP 协议探测系统资源 */
const ALLOWED_PROXY_PROTOCOLS = new Set(["http:", "https:"]);

/** 上游大模型接口代理超时时间（毫秒），适配推理模型与长文本流式响应 */
const PROXY_TIMEOUT_MS = 180_000;

/** 转发前需要剥离的浏览器专属与逐跳（Hop-by-Hop）请求头 */
const STRIPPED_REQUEST_HEADERS = [
  "host",
  "x-target-url",
  "origin",
  "referer",
  "connection",
  "keep-alive",
  "proxy-authenticate",
  "proxy-authorization",
  "te",
  "trailer",
  "transfer-encoding",
  "upgrade",
];

// https://vite.dev/config/
export default defineConfig({
  plugins: [
    vue(),
    {
      name: "dynamic-cors-proxy",
      configureServer(server) {
        // 在 Vite 开发服务器上注册 /cors-proxy 中间件，
        // 利用 Node.js 原生 http/https.request 进行流式管道转发（原生支持 SSE 流式输出），
        // 完全避免 fetch 的自动解压缩及 Header 长度不匹配问题。
        server.middlewares.use((req: IncomingMessage, res: ServerResponse, next: () => void) => {
          if (!req.url?.startsWith("/cors-proxy")) {
            return next();
          }

          // 1. 从请求头中提取真实的目标 API 地址（Origin 部分）
          const targetOrigin = ((req.headers["x-target-url"] as string) || "").trim();
          if (!targetOrigin) {
            res.statusCode = 400;
            res.end("Missing X-Target-Url header");
            return;
          }

          // 2. 去除 /cors-proxy 前缀，保留完整的 API 路径与查询参数
          const apiPath = req.url.replace(/^\/cors-proxy/, "") || "/";

          // 3. 安全解析并校验目标 URL（仅允许标准 http/https 且禁止内嵌凭据）
          let targetUrl: URL;
          try {
            const originUrl = new URL(targetOrigin);
            if (!ALLOWED_PROXY_PROTOCOLS.has(originUrl.protocol)) {
              res.statusCode = 403;
              res.end("Forbidden target protocol");
              return;
            }
            if (originUrl.username || originUrl.password) {
              res.statusCode = 400;
              res.end("Credentials in target URL are not allowed");
              return;
            }
            targetUrl = new URL(apiPath, originUrl.origin);
            if (targetUrl.origin !== originUrl.origin) {
              // 防止路径穿越或开放重定向篡改目标主机
              res.statusCode = 403;
              res.end("Target origin mismatch");
              return;
            }
          } catch {
            res.statusCode = 400;
            res.end("Invalid target URL");
            return;
          }

          // 4. 构建安全的转发请求头，剔除逐跳头部与敏感来源字段
          const forwardHeaders: Record<string, string | string[] | undefined> = { ...req.headers };
          for (const key of STRIPPED_REQUEST_HEADERS) {
            delete forwardHeaders[key];
          }
          forwardHeaders["host"] = targetUrl.host;

          // 5. 按协议选择 http 或 https 模块发起流式请求
          const isHttps = targetUrl.protocol === "https:";
          const doRequest = isHttps ? httpsRequest : httpRequest;

          const proxyReq = doRequest(
            {
              hostname: targetUrl.hostname,
              port: targetUrl.port || (isHttps ? 443 : 80),
              path: targetUrl.pathname + targetUrl.search,
              method: req.method,
              headers: forwardHeaders,
              timeout: PROXY_TIMEOUT_MS,
            },
            (proxyRes) => {
              // 透传上游响应状态码与响应头，并禁用代理缓冲以确保 SSE 实时送达浏览器
              const responseHeaders = { ...proxyRes.headers };
              res.writeHead(proxyRes.statusCode || 502, responseHeaders);
              proxyRes.pipe(res);
            },
          );

          proxyReq.on("timeout", () => {
            proxyReq.destroy(new Error("Upstream proxy request timed out"));
          });

          proxyReq.on("error", (err) => {
            console.error("CORS Proxy Error:", err.message);
            if (!res.headersSent) {
              res.statusCode = 502;
              res.end(`CORS Proxy Error: ${err.message}`);
            } else {
              res.end();
            }
          });

          // 客户端主动断开（如用户取消生成）时同步释放上游连接
          req.on("aborted", () => {
            proxyReq.destroy();
          });

          // 将浏览器请求体通过流式管道直接转发至目标服务端
          req.pipe(proxyReq);
        });
      },
    },
  ],
  
});
