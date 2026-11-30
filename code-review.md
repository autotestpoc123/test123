建议尽快撤销线上 script-src 里的 'unsafe-inline'。 如果浏览器实际收到的是 script-src 'self' 'unsafe-inline'，它会允许页面里的内联 JavaScript 执行，放行范围包括其他 onload、`onclick` 和内联 <script>。如果应用存在 HTML 注入漏洞，恶意脚本就可能在已登录用户的页面中运行，读取页面数据或以该用户身份操作。这个配置说明防护减弱，单凭它不能判断已经发生攻击。MDN 对 script-src 的说明

我已在当前 Angular 21 项目修复了触发原因。 生产构建现在设置了 optimization.styles.inlineCritical: false。本地重新构建通过，新 index.html 直接加载 styles-PRIVYQIT.css，内联事件属性为 0。仓库的 web.config 已经是 script-src 'self'。其中 style-src 里的 'unsafe-inline' 用于 Angular 组件样式，这次只需收回线上对 script-src 的放宽。[构建配置 (line 67)](/C:/Users/lxzxc/workspace/ui/angular.json:67) · [IIS 配置 (line 41)](/C:/Users/lxzxc/workspace/ui/src/web.config:41) · [验证后的入口文件](/C:/Users/lxzxc/workspace/ui/.tmp/angular21-csp-verify/browser/index.html)

建议按这个顺序上线，避免恢复严格策略时旧页面再次丢失样式：
1. 先发布新 UI。 用正式生产 API 配置重新构建，把新 index.html 和配套资源发布到各 IIS 节点。本地验证包使用仓库默认的 localhost:8443，上线应使用正式制品。
2. 确认用户已能拿到新入口，再收紧 CSP。 从生产域名打开 DevTools → Network → 主页面请求 → Response，确认样式链接没有 media="print" 和 onload。如果 F5 缓存了旧入口，先刷新该缓存，然后将线上脚本指令恢复为 script-src 'self'。
3. 从浏览器验证最终结果。 检查同一主页面请求的 Response Headers，确认实际收到的 Content-Security-Policy 中 script-src 没有 'unsafe-inline'。正常刷新后确认页面样式生效、Console 没有新增内联事件违规，再走一遍登录、搜索和头像页。以上生产端步骤仍待现场验证。
