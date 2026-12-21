登录用户 Tom

第一次打开 Alice Profile
    ↓
alice:256 请求挂起
    ↓
Tom 切换到 Bob Profile
    ↓
Tom 再次打开 Alice Profile
    ↓
发现 inflight 已有 alice:256
    ↓
复用之前挂起的请求
    ↓
没有新的 256 请求

| 故障位置 | 浏览器是否发出 256 请求 | 请求是否到达 API |
|---|---|---|
| Angular `activeRequests` 满 | 否 | 否 |
| Angular `inflight` 复用 | 不重复发送 | 不重复到达 |
| F5 / IIS 转发异常 | 是 | 不一定 |
| 后端 `_inflight` 挂起 | 是 | 是 |
| NAS 读取挂起 | 是 | 是 |


| 优先级 | 可能原因 | 判断依据 |
|---|---|---|
| 高 | 当前 Tab 的 `activeRequests` 已满 | 可以解释灰色占位图、新请求没有发出 |
| 高 | 当前 Tab 已有相同 MSID 的挂起请求 | 可以解释其他用户的小图继续正常加载 |
| 中 | F5、IIS 或网络连接异常 | 需要确认浏览器是否存在 Pending 请求 |
| 中 | 后端 `_inflight` 或 NAS 阻塞 | 需要检查 API 请求进入日志及处理耗时 |
| 低 | 空结果缓存 | 通常会显示默认人形图标 |


。因此，API 只记录一条 256 是符合预期的；如果两台 IIS 都完全没有这第一条 256，则需要追踪首次请求走到了哪里。 核对时尤其要区分 API 日志记录的是“请求进入”还是“请求完成”。如果日志只在完成时写入，请求挂起期间查不到记录，并不能证明它没到。


1. 登录系统，等待右上角小头像正常显示。
2. 打开 Chrome DevTools，进入 Network，过滤 photos。
3. 在 Console 中执行以下代码，模拟触发离页事件但保留当前页面。
window.dispatchEvent(
  new Event('beforeunload', { cancelable: true })
);
4. 点击右上角用户名，打开 User Profile。
5. 观察大头像及 Network 请求。

6. **建议保留第一次修复：头像服务继续不监听 `beforeunload`，同时保留对应的回归测试。** 我核对了当前代码，正式代码在 Angular 的 `ngOnDestroy()` 中清理头像资源，`beforeunload` 只在测试中模拟触发。

原因是 `beforeunload` 触发时，用户仍可能取消离开，继续使用原标签页。你在 Console 里执行 `window.dispatchEvent(...)` 也会触发监听器，但页面会继续运行。如果监听器此时销毁头像服务，`destroyed` 会保持为 `true`。之后打开 Profile 或展开 Org Tree，新的 `getPhoto()` 调用都会直接返回 `null`，**256 大图和新加载的 48 小图都不会发出 HTTP 请求**。新开标签页会创建新的服务实例，因此又能加载。[头像请求入口](ui/src/app/service/user-photo.service.ts:75) · [服务销毁逻辑](ui/src/app/service/user-photo.service.ts:384)

**后加的 15 秒和 20 秒超时不能替代这项修复。** 超时处理针对已经派发、一直等不到结果的请求。服务被提前销毁时，请求在入口就已结束，超时机制没有机会生效。

现有回归测试也值得保留。它模拟触发 `beforeunload` 后留在原页，检查已显示头像的 Blob URL 仍然有效，并验证同一标签页还能请求 Profile 的 256 和另一位 Org Tree 用户的 48。这直接覆盖了你手动复现的现象。至于最初用户报告的持续灰圈，现有证据仍不足以确定当时也触发了 `beforeunload`。[回归测试](ui/src/app/service/user-photo.service.spec.ts:684)



**保留头像队列、F01 和 F02，共涉及 8 个文件：4 个实现文件、4 个回归测试文件。**

| 修复范围 | 实现文件 | 回归测试文件 |
|---|---|---|
| 头像队列调度、超时与恢复 | [src/app/service/user-photo.service.ts](ui/src/app/service/user-photo.service.ts) | [src/app/service/user-photo.service.spec.ts](ui/src/app/service/user-photo.service.spec.ts) |
| 头像请求处理、页头与预览共享请求 | [src/app/interceptor/custom-request-interceptor.service.ts](ui/src/app/interceptor/custom-request-interceptor.service.ts) | [src/app/components/user-view/user-view-photo.spec.ts](ui/src/app/components/user-view/user-view-photo.spec.ts) |
| **F01** · 取消底层 HTTP 请求 | [src/app/interceptor/oidc.authorization.interceptor.ts](ui/src/app/interceptor/oidc.authorization.interceptor.ts) | [src/app/service/user-photo-http.spec.ts](ui/src/app/service/user-photo-http.spec.ts) |
| **F02** · 切换用户后防止旧响应覆盖当前头像 | [src/app/components/user-view/user-view.component.ts](ui/src/app/components/user-view/user-view.component.ts) | [src/app/components/user-view/user-view.component.spec.ts](ui/src/app/components/user-view/user-view.component.spec.ts) |

单独提取头像补丁时，`custom-request-interceptor.service.ts` 只取 `URL_GET_USER_PHOTO` 相关改动。该文件中的 `GROUP_EXPORT_HANDLES_ERRORS` 属于 Excel 导出。
