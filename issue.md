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
