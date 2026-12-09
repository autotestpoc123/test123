# 第二轮设计评审处置矩阵

2026-12-09 · Windows 11 Edge 与受管 iPhone Edge · 提交定向独立复审

第二轮输入共 13 项，独立评审状态为 **5 Closed、2 Partially Resolved、1 Open、5 Pending Validation、0 Reopened**。下表保留该状态，将架构师本轮的处置与仍需何人出具证据并列。另有四项 R2 风险，单独编号。整案设计暂缓批准。[第二轮原文](design-review-round-2.md) · [v2](validated-design-v2.md) · [v3](validated-design-v3.md) · [验证计划](validation-plan.md)

## 三项未完成的设计决策

| 发现 | 第二轮状态 | 本轮处置 | 建议复审结论与解除条件 |
| --- | --- | --- | --- |
| DR-001 登录与深链接 | Partially Resolved | 接受须明确唯一发起方和 SPA 授权交接的意见。推荐现有 SPA OIDC。 | 已给出主方案和网关替代条件。保持整案设计阻塞，直至身份、发布方签认并出示 DR-006 前置证据。完整退出、回跳和服务器拒绝还须集成验收。[v3 登录设计](validated-design-v3.md#identity) |
| DR-002 筛选角色报表 | Open | 接受授权与文件保护缺口。推荐按组、角色和点击选中 ID 在服务端生成。实际选用契约仍待 API、数据负责人明确。 | 保持 Open。签认版本和数据保护条款是整案批准条件。用户确认此项也阻塞发布，部署服务的允许、拒绝、受管交付和保护结果是发布条件。[v3 导出契约](validated-design-v3.md#exports) |
| DR-009 群组身份、角色和数量 | Partially Resolved | 接受需明确数据字典及消费端兼容性的意见。将 v2 的原则具体到键、主体、字段优先级和空单元格。 | 设计规则可独立复审。目录、API、产品及数据方签认语义和映射夹具后再实施相关聚合与报表。本项不妨碍独立审阅布局。[v3 数据约定](validated-design-v3.md#groups) |

### DR-001 · 登录由谁发起，API 凭什么放行

- **已核实。** 对照 Git 基线与工作树，八条相同业务路由从库守卫改为直接放行。`/auth`、错误和退出路由另外注册。根组件调用 `checkAuth()`，成功后才设置应用访问令牌和账号。超时页的 Login 返回首页。项目现有路径可处理 OIDC 回调，仓库证据没有建立网关登录与 SPA 取得可用 API 凭据之间的交接。[路由](../../src/app/app-routing.module.ts#L13) · [根组件](../../src/app/app.component.ts#L20) · [Login](../../src/app/components/logout/logout.component.ts#L12)
- **v2 的不足与取舍。** v2 同时列出网关与 SPA，缺少默认发起方、身份未定态和谁负责注销。直接恢复全部守卫可能与部署网关重复发起登录。推荐 SPA 借助已安装库管理业务深链接和回调，公开配置必须先与 QA 清单匹配。网关方案可保留企业统一登录，但需提供受支持的身份与授权交接、退出责任和可测试的拒绝路径。单凭被放行的路由或门户页面无法确定实际 API 权限。[v2 登录条款](validated-design-v2.md#session) · [运行时配置选择](../../src/app/service/config.service.ts#L23)
- **风险与关闭证据。** 重点是回调循环、有效却错环境的身份配置、跨标签页残留以及换账号前积压请求。身份和发布方需给出版本化环境清单、唯一发起方、已注册回调及注销责任。干净会话从带编码记录、查询、片段的链接返回原处。获准账号收到预期业务记录，未认证和无权限分别得到真实 401/403。用脱敏事件顺序记录身份确定、首次受保护调用和退出。R2-02 另验证旧请求发送次数为零。[审批前与集成验证](validation-plan.md#dr006) · [发送验证](validation-plan.md#dispatch)

### DR-002 · 谁为筛选后的文件授权和施加保护

- **已核实。** 当前筛选分支按点击快照组行，读取通用标签元数据，在客户端生成文件。无筛选时调用组和角色范围的 GET。另有设计稿拟新增带 `userIds` 的 POST。现有测试明确允许无标识人员参与本地导出。本轮复跑的模拟服务用例要求 POST 为 404。模拟 GET 通过仅能证明该模拟契约。[组件](../../src/app/components/common/user-table/user-table.component.ts#L259) · [无人员标识用例](../../src/app/components/common/user-table/user-table-export.spec.ts#L80) · [后端草案](../../group_filtered_excel_export_backend_design.md#L23) · [模拟断言](../../mock-server/group-members-export.test.js#L38)
- **v2 的不足与取舍。** v2 有待签清单，却没有推荐谁执行逐次授权，也没有解决标识缺失时能否返回完整行集。推荐服务端同时校验调用者、组、角色、权威总人数和每个选中标识，再输出与整组 GET 一致的保护。未提供唯一标识或名单已变时整单失败、重新取数。此选择增加接口和 DTO 覆盖依赖。若负责人选择继续本地生成，则须接受源数据可导出的权限模型，并证明权威人数、分类保护和允许交付目的地都能落实。两种路径各自有一套可签认的成立条件。[v3 契约与替代方案](validated-design-v3.md#exports)
- **风险与关闭证据。** 风险包括错误收件应用、标签存在而所需加密缺失、漏行、成员在点击后变更及旧账号文件晚到。API 与数据负责人需共同签认可定位版本的请求、响应、允许/拒绝、快照和保护口径。服务端用 199/200/201 人夹具、允许和拒绝调用验证，用户端核对跨页选中人、列和值、文件保护、获准及受限接收方。签认前不改变现有 API 契约。[P3 角色与人数验证](validation-plan.md#p3)

### DR-009 · 群组等价、角色主体和未知值

- **已核实。** Profile 按 `MailGroup.Name` 聚合 MemberOf、OwnerOf、ModeratorOf，遇同名会舍弃后续关系。模板按可缺失的 Mail 跟踪。角色筛选读 `MyRoles`。Owners 在界面可回退到 `Owners` 数组，Excel 只查 `OwnersDN` 并在其缺失时写 0。上轮用三条仓库夹具观察到界面各为 1 而报表各为 0。[聚合](../../src/app/components/user-view/user-view.component.ts#L115) · [模板](../../src/app/components/common/group-table/group-table.component.html#L53) · [工作簿](../../src/app/components/common/group-table/group-table.component.ts#L174) · [夹具](../../mock-server/fixtures/groups.json)
- **v2 的不足与取舍。** v2 提出稳定键、角色并集和未知留空，未写清命名空间、别名缺证时的优先级及哪个主体拥有角色。名称在源间易冲突。无条件用邮箱大小写折叠、DN 或假定新 GUID 也缺目录保证。推荐用目录承诺的稳定键，现有 DTO 先核实主邮箱及权威别名。无法证明等价就保留各行。本人和他人 Profile 都用被查看人的关系生成并集，一般搜索按 API 明确的查看者语义。Owners 采用 DN 数组优先、Owners 数组后备。已知空数组写数值 0，两者缺失推荐 Excel 空单元格。[字段及缺省](validated-design-v3.md#groups)
- **风险与关闭证据。** 保守处理可能多显示一行，错误合并则会丢群组、混角色。既有消费工具可能把空单元格当零，或要求数字。目录和 API 方须确认标识范围、大小写/别名、改名、角色主体。数据方用实际消费工具核对空值兼容。用同名异组、同组别名、无标识多行、另一人的资料及各 Owners 组合比对屏幕、筛选、链接和工作簿。缺少确认时冻结相关映射，保留该项待签。[验收夹具](validation-plan.md#groups)

## 五项待验证

每项只列一个主分类。A 需要审批前先验证可行性，B 需要在依赖实现前选定并验证做法，C 在实施或测试阶段验证。后续完整验收仍遵循其各自的发布时间点。

| 发现 | 第二轮状态 | 分类 | 是否阻塞整案设计批准 | 带证据返回复审的条件 |
| --- | --- | --- | --- | --- |
| DR-003 目录历史 | Pending Validation | B | 否，门槛适用于历史存储实现 | 已签保留规则，两账号、双标签升级/到期/迟到写入隔离通过。[历史验证](validation-plan.md#dr003) |
| DR-006 设备 API、IIS 与身份环境 | Pending Validation | A | 是，最小部署证明支撑 DR-001 | 受管设备可达预期 QA，身份清单匹配，登录方交接与一次真实受保护请求可证。完整 IIS 错误和工作簿验收到集成阶段完成。[部署验证](validation-plan.md#dr006) |
| DR-007 照片解码与内存 | Pending Validation | B | 否，门槛适用于照片表示及缓存实现 | 真实策略下两端解码，最旧设备预算和账号隔离原型通过。[图片验证](validation-plan.md#dr007) |
| DR-011 键盘、VoiceOver、Teams | Pending Validation | C | 否，须在发布候选验收前完成 | 两端各输入方式与两个真实 Teams 入口均通过，接收人及动作次数可核对。[交互验证](validation-plan.md#dr011) |
| DR-013 制品与回滚 | Pending Validation | C | 否，须在上线放行前完成 | 三个制品及其配置能取回、摘要相符，在隔离 QA 确实恢复并复验。[制品验证](validation-plan.md#dr013) |

## 四项关联风险的处置

| 发现 | 本轮判断及依据 | v3 修订、验证与剩余风险 |
| --- | --- | --- |
| R2-01 · 高 · 查看者切换后的照片 | 接受。根服务缓存键只有目标与尺寸。缓存命中可跳过请求，活动任务可在视图离开后结束，全局销毁会令服务永久停止。[缓存](../../src/app/service/user-photo.service.ts#L64) · [终止](../../src/app/service/user-photo.service.ts#L301) | 每个已验证会话独立缓存与进行中工作，作废待转换内容及屏幕引用，下个账号可重新取图。用 48/256、A 可看 B 被拒、B 有权限及晚到转换验证。剩余风险为实际 HTTP 缓存与最旧设备内存。[v3 照片](validated-design-v3.md#photos) · [DR-007](validation-plan.md#dr007) |
| R2-02 · 高 · 等待令牌的旧请求 | 接受。现有拦截器重读共享令牌并再发出请求。DR-004 限制发送目的地，DR-008 限制结果和保存，两者均无法独立保证发起者仍是同一会话。[轮询与发出](../../src/app/interceptor/oidc.authorization.interceptor.ts#L22) | 绑定发起会话，在最终转发前复核。模拟处理器观测同会话续期发送 1 次、跨会话旧请求 0 次。剩余风险为双拦截器顺序与跨标签页失效通知延迟。[发送验证](validation-plan.md#dispatch) |
| R2-03 · 中 · 不可达的角色筛选场景 | 接受。Angular 模板解析确认 5 张角色表中只有两张有筛选。报告 200 且成员列表省略时走说明分支。[五表配置](../../src/app/components/group-view/group-view.component.html#L189) · [说明分支](../../src/app/components/group-view/group-view.component.html#L231) | P3 分开验 5 个无筛选 UI、2 个筛选 UI 和缺表场景。服务另验全部角色、权威计数及操作授权。剩余证据依赖 DR-002 契约与部署夹具。[P3](validation-plan.md#p3) |
| R2-04 · 中 · 键盘横滑与组合筛选证据不足 | 接受。原提案要求两端有序结果一致、旋转后保留设置。v2 的 P2 未逐一指定进入、识别、滚动和离开区域，以及组合筛选的结果对照。[提案](proposal.md) · [v2 验收](validated-design-v2.md#acceptance) | P2 规定第 2 页起步、逐项设/清、两个条件交集的记录标识、双表焦点、触控及键盘退出。剩余证据依赖真机软键盘、VoiceOver、外接键盘。[P2](validation-plan.md#p2) |

<a id="evidence"></a>
## 五项已关闭设计与本轮实测

| 发现 | 第二轮状态 | 延续的设计和回归条件 |
| --- | --- | --- |
| DR-004 令牌目标 | Closed | HTTPS 源、端口、完整 API 路径边界和精确公开版本读取的最终请求判定。R2-02 增加同一目标上的发起者核对。[v2 边界](validated-design-v2.md#session) |
| DR-005 群组备注 | Closed | Angular 绑定处净化或纯文本，样本核对允许的格式和链接。[v2 绑定要求](validated-design-v2.md#rendering) |
| DR-008 过期结果和保存 | Closed | 慢 A 快 B、换组/换账号/离页、点击后编辑原筛选时的快照。R2-01 涉及根服务缓存的独立生命周期。[v2 结果归属](validated-design-v2.md#results) |
| DR-010 分页校正 | Closed | 两张表都覆盖 16→1、空集、保留有效页和 320px 的首末页操作。[v2 分页](validated-design-v2.md#layout) |
| DR-012 最大普通群组工作簿 | Closed | 整份输入数组、事先认可的数据规模与容差、最旧设备实测至获准应用打开。[v2 性能验收](validated-design-v2.md#acceptance) |

本轮复核以相同工作树为准，HEAD 为 `6f53b1e`。按前轮清单对 152 个构建和测试输入重新取 SHA-256，得到 `a17a023b16c96697444793eb977526b1ed87c8d6766800ca17acf1b2840786f8`，依赖锁摘要与两轮记录一致。用当前安装的 Angular 模板解析器验证五张角色表的筛选绑定，用 Git 基线与实际路由文件核对八条业务路由的守卫。运行 `node --test mock-server/group-members-export.test.js` 得到 **1/1 通过**。[指纹口径](review-resolution-round-1.md#verification) · [模拟用例](../../mock-server/group-members-export.test.js)

两项完整优化构建通过、桌面 Edge Karma 135/135、1.80 MB 初始包超过 1.50 MB 告警值及独立 spec AOT 144 条诊断均为前轮记录。本轮验证聚焦上述源码、模板、模拟契约和文档。当前无部署身份、真实导出保护、受管 iPhone 或制品恢复实测。待补的证据不会随本轮文档交付而自动关闭。[第二轮实测基线](design-review-round-2.md) · [现场验证计划](validation-plan.md)
