# 前端代码审查记录

**审查结论为修改后再合并。** 当前工作区共有 8 项发现，其中 High 2 项、Medium 5 项、Low 1 项。发布前优先处理业务路由无条件放行（F05）和旧请求覆盖当前用户资料（F02）。

审查范围包括头像队列、HTTP 拦截器、User Profile，以及同一工作区内待提交的路由、表格和导出改动。以下编号与原审查意见一致。

## 头像与 User Profile

### F01 · Medium · 看门狗释放并发位后，底层 HTTP 订阅仍可能存活

**位置**　[授权拦截器，第 14、41 行](../../src/app/interceptor/oidc.authorization.interceptor.ts#L41) · [头像服务，第 221、260 行](../../src/app/service/user-photo.service.ts#L221) · [HTTP 集成测试，第 67 行](../../src/app/service/user-photo-http.spec.ts#L67)

**问题与影响**　授权拦截器在内部用 `lastValueFrom(next.handle(authRequest))` 订阅 HTTP，再用 `from()` 将 Promise 返回给调用方。20 秒看门狗触发后，头像服务执行 `finalize` 并派发下一批请求，但取消外层订阅无法传递给 Promise 内部的 HTTP 订阅。15 秒原生超时能中止常规传输超时，服务销毁或仅由看门狗终止的路径仍受影响。

使用实际服务和拦截器、模拟始终不响应的传输层，得到以下计数。底层订阅数是本地模拟值。

| 时点 | 服务记录的活动请求 | 底层活动订阅 |
|---|---:|---:|
| 首批请求派发后 | 4 | 4 |
| 看门狗触发并派发下一批后 | 4 | 8 |
| 头像服务销毁后 | 0 | 8 |

**建议修复与验证**　将等待令牌和派发请求放在同一条可取消的 Observable 链中，可用 `defer`、`timer` 和 `switchMap`，保留原有令牌等待上限与请求头行为。集成测试应分别断言看门狗到期和服务销毁会取消底层订阅。现有测试允许 `old.cancelled` 为假，只验证了迟到响应不会覆盖缓存。

### F02 · High · 迟到的用户资料响应会覆盖当前 Profile

**位置**　[UserViewComponent，第 69 行发起查询](../../src/app/components/user-view/user-view.component.ts#L69) · [第 88 行订阅资料响应](../../src/app/components/user-view/user-view.component.ts#L88)

**问题与影响**　每次资料查询都独立订阅，仅在组件销毁时取消。路由从 Alice 切到 Bob 时，同一个组件可以继续接收 Alice 的响应。本地复现中，Bob 先返回并显示，随后 Alice 的响应覆盖了用户资料。此时地址栏仍指向 Bob，页头却会加载 Alice 的头像。迟到的失败响应也会清空当前用户并关闭弹窗。

**建议修复与验证**　用路由参数驱动的 `switchMap` 管理资料查询，或在每次切换用户时显式取消上一笔查询。成功和错误处理均应只更新当前路由对应的用户。增加两个经路由切换的测试，分别在 Bob 加载后送达 Alice 的成功和失败响应，断言资料及头像仍属于 Bob。

### F03 · Medium · 浏览器无法解码的 JPEG 会被成功缓存一小时

**位置**　[头像服务，第 230 行](../../src/app/service/user-photo.service.ts#L230) · [头像组件，第 153 行](../../src/app/components/common/user-avatar/user-avatar.component.ts#L153)

**问题与影响**　非空响应通过 `image/jpeg` 类型检查后，服务立即创建 Blob URL 并按成功结果缓存。浏览器解码失败时，`onImageError()` 只清除当前组件的照片。模拟无效 JPEG 后再次打开同一用户，HTTP 请求总数仍为 1，组件复用了相同的坏 URL，缓存剩余时间约为一小时。用户可见的表现是反复出现默认头像。原始事故的持续灰圈仍需要现场证据确认。

**建议修复与验证**　由组件将解码失败的具体 `SafeUrl` 通知服务。仅当它仍对应当前缓存条目时，按既有 30 秒失败缓存处理，并保留引用计数及释放规则。测试应覆盖失败后重新打开、30 秒后成功恢复，以及旧图片的迟到错误不会淘汰新图片。

### F04 · Medium · 两个用户都缺少 LoginID 时会被判定为同一人

**位置**　[UserViewComponent，第 111 行](../../src/app/components/user-view/user-view.component.ts#L111)

**问题与影响**　`isSelfProfile` 会比较两个可选的 `LoginID`。当两者都是 `undefined` 时，相等判断为真。本地使用 MSID 不同的 Tom 和 Alice 复现后，Tom 查看 Alice 会看到仅面向本人的 “Edit photo” 链接和 “My groups” 标签。

**建议修复与验证**　先确认双方标识都非空，再按目录身份规则比较。若 MSID 是项目的权威标识，可使用规范化后的 MSID。覆盖标识缺失、两个不同用户及同一用户三种情况。

## 同一工作区的其他改动

### F05 · High · 所有业务路由均无条件放行

**位置**　[业务路由，第 18 行起](../../src/app/app-routing.module.ts#L18) · [根模板，第 6 行](../../src/app/app.component.html#L6) · [首页历史记录，第 116 行](../../src/app/components/home-view/home-view.component.ts#L116)

**问题与影响**　原有 OIDC 路由守卫被替换成 `canActivate: [() => true]`，生产构建也会使用这份配置。根模板始终渲染路由出口，未登录访问者可激活业务组件。首页会从本地存储读取最近查看的人员和组，因此共享浏览器上残留的目录历史可能在未经登录时展示。这条读取路径不经过后端 API 鉴权。

**建议修复与验证**　发布前恢复受保护路由的 OIDC 守卫。如本地 mock 需要跳过登录，将开关限定在显式启用的本地配置中。增加路由测试，断言未登录访问受保护页面时不会激活组件或渲染历史记录。

### F06 · Medium · 替换搜索结果后页码可能越界，导致有结果却显示空表

**位置**　[人员表数据输入，第 120 行](../../src/app/components/common/user-table/user-table.component.ts#L120) · [行分页，第 139 行](../../src/app/components/common/user-table/user-table.component.html#L139) · [分页控件，第 242 行](../../src/app/components/common/user-table/user-table.component.html#L242) · [组表数据输入，第 100 行](../../src/app/components/common/group-table/group-table.component.ts#L100)

**问题与影响**　替换 `userArray` 会重建筛选选项，但会保留旧页码。本地从第 2 页切换到仅有 1 条匹配记录的新结果后，匹配数为 1、渲染行数为 0。由于总数不足一页，分页控件也被隐藏。组表采用同样的页码处理方式。

**建议修复与验证**　新查询到达时重置页码，或在数据刷新时按筛选后的结果数将页码限制在有效范围。为人员表和组表增加回归测试，从第 2 页替换为单条结果，断言该记录可见。

### F07 · Medium · 导出功能会把 HTTP 200 的 HTML 错误页保存成 Excel 文件

**位置**　[人员表服务端导出，第 273 行](../../src/app/components/common/user-table/user-table.component.ts#L273)

**问题与影响**　导出成功回调只检查 `file.size`。本地传入非空的 `text/html` Blob 后，回调调用了 `saveAsExcelFile()`。代理或认证网关若以 HTTP 200 返回登录页，用户会得到无法作为工作簿打开的 `.xlsx` 文件，界面也不会提示导出失败。

**建议修复与验证**　按后端契约校验响应 MIME 类型，将 HTML 和 JSON 送入导出失败处理。如果契约支持通用二进制类型，再校验内容是否为预期工作簿。测试应覆盖 HTML、JSON、空文件和有效 XLSX，并验证失败时不会触发下载。

### F08 · Low · 组列表错误地使用 IsRestricted 显示 ACL 标识

**位置**　[组表模板，第 125 行](../../src/app/components/common/group-table/group-table.component.html#L125)

**问题与影响**　“Restricted” 列的 Yes/No 和 “(ACL)” 后缀都由 `IsRestricted` 决定。模型、详情页和筛选器另有独立的 `IsACLEnabled` 字段。因此，受限制但未启用 ACL 的组也会显示为 “Yes (ACL)”。

**建议修复与验证**　用 `IsRestricted` 渲染 Yes/No，用 `IsACLEnabled` 决定是否显示 ACL 后缀。覆盖两个布尔值的四种组合，并核对列表与详情页显示一致。

## 原审查验证结果

| 检查 | 结果 |
|---|---|
| Angular ChromeHeadless 全量回归 | 157/157 通过 |
| mock 服务端导出测试 | 1/1 通过 |
| 头像服务相关差异的空白检查 | 通过 |
| 实际 TypeScript 实现配合受控依赖进行本地模拟 | 复现 F01、F02、F03、F04、F06、F07 |
| 路由配置、模板与模型核查 | 确认 F05、F08 |

在头像服务内部，256 请求优先级、同级 FIFO、请求超时、30 秒失败缓存及 `finalize` 释放服务并发位均通过了已有验证。F01 涉及服务与授权拦截器之间的取消传播。原审查使用本地模拟验证这些行为，实际办公地点的 F5/IIS 链路仍待现场验证。

## 修复优先级

| 优先级 | 审查意见 |
|---|---|
| P0 · 发布前完成 | F05 恢复路由守卫，F02 隔离迟到的用户资料响应 |
| P1 · 头像及 Profile 可靠性 | F01 传播 HTTP 取消，F03 处理解码失败缓存，F04 修正本人判断 |
| P2 · 表格及导出正确性 | F06 修正页码，F07 校验导出文件，F08 修正 ACL 标识 |
