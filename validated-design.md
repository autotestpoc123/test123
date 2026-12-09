# Windows 11 与 iPhone Edge 目录应用适配设计评审

2026-12-08 · 待设计审批。评审依据为基线提交 `6f53b1e` 及工作区中已有的未提交改动。[初步提案](../../proposal.md)

**保留单张宽表、仅在表内横滑的方案可行。** 建议两端共用 Angular 页面，每张表维护一份筛选状态。要达成“全部筛选可用、各列含义正确、手机能完成原有操作”，批准范围应包括列绑定、筛选事件和触控入口的小范围修正。登录、文件交付和性能仍须在受管 iPhone 上验证。

## 可行性与架构边界

| 评审维度 | 判断与依据 |
| --- | --- |
| 技术可行性、架构兼容性 | 已有 viewport、模板驱动表单及共用人员表和群组表。Angular 21.2.25、TypeScript 5.9.3、Bootstrap 5.3.8 和现有 `AppModule` 足以实现。主搜索路由 `/search/:filter` 使用 `HomeViewComponent`。应在真实入口验证修改。[版本锁](../../package-lock.json) · [路由](../../src/app/app-routing.module.ts#L26) · [首页模板](../../src/app/components/home-view/home-view.component.html) |
| 功能完整性、向后兼容 | 搜索结果有筛选，历史记录、建议面板和部分群组角色表有不同的列和筛选配置。“全部”指当前页面为该用户提供的全部功能。手机旋转和键盘收起应保留状态。新路由沿用现有重置逻辑。桌面鼠标、键盘、另页打开群组和导出行为都是回归范围。[群组详情](../../src/app/components/group-view/group-view.component.html#L189) · [人员表状态](../../src/app/components/common/user-table/user-table.component.ts#L155) |
| 替代方案、可维护性、实施复杂度 | 布局改动较小，弹层、键盘和已有数据偏差使整体复杂度为中等。跨团队依赖集中在 QA 身份入口和设备数据策略。组件负责各自交互，共用一条表格容器样式，继续使用已安装的组件库。 |
| 安全与合规 | 同一套前端权限和 API 契约可以复用。受管 Edge 能否向指定应用交付文件、身份系统是否接受 QA 回调，以及目录历史在设备上如何清理，都需要相应负责人提供证据。 |
| 性能与扩展性 | 每页显示 15 行仍要筛选全量输入，搜索结果页请求 `EnableSizeLimit=false`。结果集增长时，主要成本来自重复筛选、头像请求和工作簿生成。当前没有手机耗时基线。[完整搜索](../../src/app/components/home-view/home-view.component.ts) · [人员筛选管道](../../src/app/pipes/filter-users.pipe.ts#L22) |
| 测试与部署风险 | Karma 测试目标只加载项目样式，脚本列表为空，而应用构建加载 Bootstrap 样式及脚本。组件测试可验证数据与绑定，菜单、IIS 深链接、登录回跳和文件保存要用接近生产的 QA 制品验证。[构建及测试目标](../../angular.json) |

## 关键决策与可选方案

### 1. 表格的滚动边界和弹层

| 方案 | 收益 | 代价与适用条件 |
| --- | --- | --- |
| 仅在现有表格外加 Bootstrap 响应式容器 | 改动最少，原生表头、筛选和行可以同步横滑。 | 人员 Contact 列含有行内电话下拉菜单，末行或单行可能被滚动容器裁切。适合先做布局对照。[人员表](../../src/app/components/common/user-table/user-table.component.html#L187) · [Bootstrap 响应式表格说明](https://getbootstrap.com/docs/5.3/content/tables/#responsive-tables) |
| **单张表局部横滑，单独处理会被裁切的菜单** | 保留全部列和现有筛选，兼容 Windows 布局。标题、表级操作和分页位于滚动区外。电话入口仍位于所属行。 | 推荐。先测现有菜单。若末行被裁切，使用已安装的 ng-bootstrap 下拉菜单挂到 `body`，保留关联、关闭和焦点返回。该触发器由一个库控制。若浮层仍无法在软键盘和旋转时可靠定位，再比较单行内展开号码的方案。 |
| 手机卡片配单独筛选区 | 在每条记录字段较少时更易纵向浏览。 | 同时维护两种字段映射、筛选布局、行操作与无障碍结构。项目已有多处复用入口，且用户已选定横向查看全列，因此本轮采用单表方案。 |

容器按实际可用宽度收缩，允许表格保留必要列宽。先定位溢出的父级，再局部调整。现有 `html` 滚动、`body` 和 `.main-content` 裁切会影响弹层和页面纵滑。表头使用原生语义，滚动区可通过键盘进入、横移和离开，有可辨识名称和可见焦点。320 CSS 像素宽时，二维数据表可在内部滚动，其余内容仍需重排。[全局样式](../../src/styles.css#L26) · [W3C Reflow](https://www.w3.org/WAI/WCAG22/Understanding/reflow.html)

### 2. 列含义、筛选和分页

- **列必须用业务值验收。** 群组表五个表头对应四个数据格，Owners 数量出现在 My role 下，Email 操作落在 Owners 下。人员表 Title 与 Division 都绑定 Division。Angular 将 MSID 与 Cost Center 两处标记解析为文本。建议把现有字段逐一映射回相应列，用 Title 与 Division 不同、角色与 Owners 数量不同的 QA 数据验证。群组角色可沿用筛选管道已经读取的 `MyRoles`，空值按现有约定展示。把桌面截图当作唯一基准会复制已有错误。[群组模板](../../src/app/components/common/group-table/group-table.component.html#L52) · [群组角色筛选](../../src/app/pipes/filter-groups.pipe.ts) · [人员模板](../../src/app/components/common/user-table/user-table.component.html#L152)
- **按输入值更新筛选。** 当前文字框的 `keydown` 会触发回到第一页，人员表还据此处理城市和楼宇选项。粘贴或输入法确认未必有对应键盘事件，处理函数也可能读到上一次的值。推荐沿用 `ngModel`，以一次明确的模型变更依次更新值、匹配结果及页码，保留原生下拉框。另建手机表单或监听屏幕旋转来同步两份状态，会增加丢失筛选的机会。[人员筛选处理](../../src/app/components/common/user-table/user-table.component.ts#L210) · [Angular NgModel](https://angular.dev/api/forms/NgModel)
- **城市、楼宇选项沿用全集。** 推荐继续从当前搜索返回的所有页构建和排序候选项。组合筛选改变结果行，其他列的选择不会逐步移除候选项。新数据集替换候选项，空数据集清空候选项。用“所选城市只在第二页出现”的数据验证刷新后仍可选择、已有选择仍生效。级联缩小选项会改变桌面行为，需要独立的产品决定。[现有选项逻辑](../../src/app/components/common/user-table/user-table.component.ts#L125) · [筛选回归用例](../../src/app/components/common/user-table/user-table-filter.spec.ts)
- **行数与页数取自同一份匹配结果。** 群组行使用筛选管道，标题计数和分页读取的 `filteredGroups` 却返回原数组，会出现筛选后仍能翻到空页。建议行、计数和页数共享筛选后的集合，再分页。人员与群组继续各自维护筛选规则。若优化计算，应在输入数据或筛选值更新时重新计算。当前状态按字段原地更新，直接把管道改为纯管道会漏更新。群组清单的导出范围属于独立业务规则，见决策 4。[群组表组件](../../src/app/components/common/group-table/group-table.component.ts#L108) · [群组分页](../../src/app/components/common/group-table/group-table.component.html#L123)

### 3. 搜索、导航与详情的触控方式

导航含固定 200px 品牌区、百分比搜索区与 800px 建议内容。建议面板还嵌入一个无表头的人员表。只缩小内部 800px 容器，外层弹窗仍可能偏出屏幕。推荐在宽屏保留现有展开宽度，在窄屏按剩余空间重排导航、限制弹窗实际边界，并保留人员、群组和“查看全部”入口。搜索继续使用现有 ngx-bootstrap typeahead、3 字符门槛与 500ms 等待。若默认挂载位置导致裁切，先试库支持的容器定位。独立的全屏搜索页会新增路由及键盘状态，留作原型仍无法点选时的备选。[导航模板](../../src/app/components/common/navigation-bar/navigation-bar.component.html#L19) · [导航交互](../../src/app/components/common/navigation-bar/navigation-bar.component.ts)

详情中的 No Texting 提示目前由鼠标进入和离开触发，人员姓名单元格用点击事件导航。建议分别提供具名按钮和可聚焦的详情链接。保留桌面悬停、键盘选择建议和既有路由参数。同一手势只执行一次导航，用户可用触摸或键盘关闭弹层。保留现有允许的邮件、Teams 和企业电话处理方式。处理程序缺失时先显示可读联系信息，其他拨号方式须由企业确认。[个人详情](../../src/app/components/profile-view/profile-view.component.html#L203) · [人员行与联系入口](../../src/app/components/common/user-table/user-table.component.html#L135)

### 4. 导出内容、手势和设备策略

| 入口 | 当前契约及证据 | 推荐决策与取舍 |
| --- | --- | --- |
| 普通人员清单、普通群组清单 | 人员按全部匹配行在本地生成 Excel，跨页计算，当前上限为 200。普通群组清单直接导出原始 `groupArray`，应用筛选后也可能包含屏幕外的群组。这两条路径均未传入成员报表使用的标签元数据。[人员导出](../../src/app/components/common/user-table/user-table.component.ts#L232) · [群组清单导出](../../src/app/components/common/group-table/group-table.component.ts#L166) | 兼容性默认保留各入口现有范围，用文件内实际行集验证。由数据负责人确认普通群组的范围及两类普通清单的标签要求。如现状不符合政策，移动发布前单独批准修正。 |
| 群组详情中的成员及其他角色表 | 无筛选时由 API 返回工作簿。有筛选时先取标签元数据，再对点击时快照的全部匹配行生成工作簿。门槛按群组成员数判断，即使筛选到一行也适用。模板所显示的入口与处理函数的限制可能不一致。[群组上下文](../../src/app/components/group-view/group-view.component.ts#L54) · [导出分支](../../src/app/components/common/user-table/user-table.component.ts#L259) · [导出服务](../../src/app/service/group-members-export.service.ts) | 保留标签、角色、权限、上限、重复点击保护及失败提示，使入口状态与实际资格一致。优先在受管 Edge 实测现有保存路径。若异步响应后无法保存，建议让用户在文件就绪后再次点“保存”，仅在内存保留本次文件，取消、离页或完成即释放。需用企业允许的接收应用复验。 |

FileSaver 上游指出 iOS 保存可能依赖用户操作时机，因此需要在异步响应后实测保存。若设备策略禁止某目的地，应保留阻止结果。角色报表在必须的标签缺失或无效时应终止导出。[FileSaver iOS 说明](https://github.com/eligrey/FileSaver.js#ios) · [Microsoft 受管应用数据传输设置](https://learn.microsoft.com/en-us/intune/app-management/protection/ref-settings-ios)

有筛选的角色报表请求的是通用标签元数据，请求中没有群组标识或角色。若企业要求逐群组核验导出权限，这条路径单靠元数据响应无法提供授权证据。应由数据负责人明确规则，再决定是否另行评审服务端授权或文件交付接口。无筛选分支目前仅检查返回的文件非空，验收时还须打开工作簿、核对记录与标签。[导出服务](../../src/app/service/group-members-export.service.ts#L21) · [文件处理](../../src/app/components/common/user-table/user-table.component.ts#L269)

### 5. QA 部署、身份与性能

QA 和默认构建的源码 API 基址均为 HTTP 回环地址。在 iPhone 上它们指向手机。启动时应用先读取版本接口选择身份配置，再以浏览器 origin 拼接登录回调。首选沿用部署方已有、能在真机访问的 HTTPS 同源 API。若已有获批的独立 API 域，则核验其 HTTPS、CORS、令牌接收方和回调注册。只有发布方能确认交付时是否已替换源码配置。路由中的放行函数不能证明 API 权限。自定义拦截器按 URL 路径识别 API，跨域方案必须验证授权头只发往已批准的 API 源。[QA 配置](../../src/environments/environment.qa.ts) · [默认配置](../../src/environments/environment.ts) · [版本与身份选择](../../src/app/service/config.service.ts) · [OIDC 回调](../../src/app/auth/auth-config-http.module.ts#L21) · [授权拦截器](../../src/app/interceptor/oidc.authorization.interceptor.ts)

QA 构建关闭优化，生产构建关闭关键 CSS 内联。仓库的 IIS 配置设置 `script-src 'self'`。应在 QA 入口验证生产优化方式、最终响应头、CSS 实际加载和深链接刷新，继续使用既有 CSP。用冷缓存测首屏绘制，单独记录 TTFB。静态配置无法给出首屏慢多少毫秒。保留现有分页、搜索节流及缓存。若实际大列表超出交互预算，先减少每次变更检测中的重复筛选，再依据数据评估服务端分页或虚拟化，其影响包括结果计数、跨页筛选和导出。[构建配置](../../angular.json#L64) · [IIS 配置](../../src/web.config) · [群组筛选管道](../../src/app/pipes/filter-groups.pipe.ts#L19)

## 风险登记

可能性为基于源码的评估。“已见”表示已确认当前实现存在偏差。

| 风险 | 可能性 / 影响 | 责任角色 | 降低风险与放行依据 |
| --- | --- | --- | --- |
| 列错位、字段显示错误或筛选后出现空页 | 已见 / 高 | 前端、QA | 用已知字段及主键的夹具逐列、逐页比对。正确值优先于旧截图。 |
| 联系菜单被截断，软键盘遮住建议或悬停提示无法打开 | 中高 / 高 | 前端、可访问性 QA | 测单行、末行、横竖屏、键盘及 VoiceOver。按决策 1、3 选择弹层挂载方式。 |
| 回环地址、回调或发布配置令手机无法登录或刷新详情 | 条件已见 / 高 | 发布、身份团队 | 证实受管设备可达版本接口、允许的回调和 API。核对优化制品、IIS 入口、CSP 及拒绝访问结果。 |
| 导出行集或标签不符、文件无法由获准应用接收 | 中高 / 高 | 数据负责人、终端管理、QA | 签认各入口规则。验证允许及拒绝目的地、空文件、权限拒绝、标签失败与 200/201 边界。 |
| 手机暴露目录历史或将令牌发往错误域 | 待设备与部署核实 / 高 | 身份、终端管理 | 现有最近查看使用本地存储，确认退出、换账号及设备管理策略下的清理要求。验证 API 收件域。证据使用合成记录并遮盖凭据。[历史存储](../../src/app/service/local-storage.service.ts) |
| 大结果集输入卡顿或桌面焦点、滚动发生回归 | 中 / 中高 | 前端、QA | 在同一设备比较发布前后基线，检查筛选、头像请求和首屏。Windows 用鼠标及键盘走全链路。 |

## 验收与必做概念验证

以下均为待执行项目。概念验证优先回答可能改变设计的四个问题，每项保留设备或制品版本、合成数据、观测结果和通过条件。

| 概念验证 | 操作与通过条件 | 失败后的设计选择 |
| --- | --- | --- |
| **P1 · 真机能否完成登录并打开同一条记录** | 在生产等效 QA 入口用受管 Edge 冷启动，完成版本读取、单点登录、详情深链接刷新，再退出并试无权账户。用 `abs'test tester user`、`test/sale@abc.com.cn`、`tester&market@abc.com.cn` 验证键入和粘贴、建议、完整结果、详情返回预期记录。检查搜索关键字和详情中的编码路径在 IIS 后均指向同一对象。[搜索服务](../../src/app/service/search.service.ts) · [详情请求](../../src/app/service/user.service.ts#L27) | 区分 QA 基址、身份回调、托管路径和数据问题，交给相应负责人。后端契约变化须单独批准。 |
| **P2 · 一张表能否承载全列、全筛选与行内操作** | 以 320 CSS 像素做重排检查，再在真机竖屏、横屏、键盘打开及收起时复验。正常缩放下页面根元素 `scrollWidth ≤ clientWidth + 1px`。宽表可到最后一列，页面可纵滑。测试单行和末行联系菜单、No Texting、搜索弹层和焦点返回。人员与群组分别从第二页组合筛选、粘贴和清空，页码回到 1，字段、行数、页数与夹具一致。横滑和旋转保持条件。 | 先修列映射或模型事件，再试滚动区外弹层。仅在测得无法定位时改用行内展开。 |
| **P3 · 受管 Edge 能否交付正确的 Excel** | 对普通人员、普通群组、群组角色表分别检查行数和内容。角色表覆盖有无筛选、空结果、成员数 200/201、慢响应、重复点击和拒绝授权。获准应用能打开正确文件并识别适用标签，拒绝路径不会产出替代文件。记录允许的保存位置及拒绝提示。 | 对允许但异步保存失败的路径试“准备完成后点击保存”。策略禁止时保留限制，交数据负责人判定产品验收。 |
| **P4 · 大列表和桌面是否退化** | 使用 0、1、16 条及业务代表性最大数据集，同一设备、网络和制品配置多次比较基线与候选。记录筛选输入至绘制、冷启动首屏绘制、接口与头像请求数。横滑、旋转不触发重复搜索或头像批量重载。用 Windows 11 Edge 验证鼠标、Tab、方向键、Enter、缩放及桌面菜单，比较搜索结果与导出行集。 | 若耗时超出双方确认的基线容差，先剖析筛选和布局成本。服务端分页等架构变化另行估算。 |

**页面回归范围。** 两端都要走首页历史、完整搜索、个人 Profile 与 Groups 标签、头像预览、群组详情中的各角色表。验证切换、打开、关闭及返回，包括同屏多个表的独立菜单与筛选焦点。对配置为另页打开的群组和外部办理入口，核对目标及返回原目录的操作。[人员详情页](../../src/app/components/user-view/user-view.component.html) · [群组详情页](../../src/app/components/group-view/group-view.component.html) · [现有多表菜单测试](../../src/app/components/common/group-table/table-action-menu.spec.ts)

**发布证据。** 先运行 `npm run build` 和 `npm test -- --watch=false`，再用具备生产优化及 QA 身份配置的制品执行 P1–P4。产品和终端管理共同确认在微软支持范围内的企业最旧组合及当前组合，记录实际 iPhone、iOS、Edge 版本。Windows 记录 Edge 版本和显示缩放。保留脱敏截图、文件核对和耗时记录。如候选发布出现回归，按现有发布流程恢复上一已验证前端制品及配套配置，复测登录、样式和搜索。[Microsoft Edge 系统支持范围](https://learn.microsoft.com/en-us/deployedge/microsoft-edge-supported-operating-systems)

## 待确认事项与审批

1. **数据负责人**确认普通群组清单在筛选后应导出全部群组还是匹配群组，分别确认三类报表的标签要求，以及群组角色报表是否要求逐群组授权。这决定哪些导出可沿用现有契约，哪些需要另行设计。
2. **发布与身份团队**提供真机可达的 QA 入口、API 基址及登录回调的登记结果，说明当前流水线是否会替换回环地址。若采用独立 API 域，还需确认其授权范围。
3. **终端管理与产品**确认设备版本、允许保存或分享的应用、企业电话及 Teams 处理程序，以及退出或换账号后的目录数据保留规则。这决定哪些结果属于成功或策略预期拒绝。
4. **产品与 QA**提供代表性最大结果集及同设备性能基线容差，并确认本次纳入修正的现有偏差包括列含义、筛选后页数及可触控入口。

**本次实际验证。** 使用工作区安装的 Angular 编译器，只读解析了人员表、群组表和导航模板，并对 `tsconfig.app.json` 运行无输出的 TypeScript 和 Angular 模板诊断，错误数为 0。解析树确认群组的 5 个表头与 4 个数据格，以及人员表两处普通文本。完整构建、Karma、QA 部署和真机 P1–P4 均未执行。设计等待审批。
