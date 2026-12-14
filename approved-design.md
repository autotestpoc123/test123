# Windows 11 与受管 iPhone Edge 目录应用适配 · 已批准技术设计

2026-12-10 · 已批准 · 来源版本 v4

**用户已批准 v4。本文是后续 Jira 规划和技术实现的权威设计依据。** 规划条目以本文的范围、架构决策和验收条件为准，可按既有 DR、CM、R2 编号及 P1–P4 验收场景追溯。验证计划提供操作步骤和判定标准，前序版本与处置矩阵保留评审历史。身份、API、数据及发布负责人的签认和现场验证分别记录实际进度。[批准所据的 v4](validated-design-v4.md) · [跨模型处置矩阵](cross-model-review-resolution.md) · [技术验证计划](validation-plan.md)

## 批准范围与架构基线

Windows 11 Edge 与受管 iPhone Edge 共用现有目录应用。手机页面纵向滚动，宽表在自身区域横滑，保留每个入口已有的列、筛选和操作。范围涵盖人员与群组表、搜索建议与完整搜索、资料及群组详情、历史、照片、联系操作，以及普通人员、普通群组和群组角色三类报表。Windows 保留键鼠操作，iPhone 覆盖触控、软键盘、外接键盘与 VoiceOver。两端以同一组 QA 业务数据验收。[原始业务需求](proposal.md)

共用现有 `AppModule`、路由、人员表、群组表、模板驱动筛选和 RxJS 服务。工作树锁定 Angular 21.2.25、TypeScript 5.9.3、RxJS 7.8.2、Bootstrap 5.3.8 和 ng-bootstrap 20.0.0。手机适配集中在容器宽度、操作入口和焦点。数据与导出的语义适用于两端。身份注册、API 扩展和企业数据保护由相应负责人另行授权。[项目配置](../../angular.json) · [依赖锁](../../package-lock.json) · [应用模块](../../src/app/app.module.ts)

本稿核对的 UI 为 `6f53b1e` 加当前未提交文件，152 个构建与测试输入的摘要与前两轮一致。外部评审引用 UI `9c4c16f` 与 API `e589860`，本地无法核对这对提交或将其映射到 QA 包。相邻 API 目录缺少报告引用的导出控制器和服务。发布方须将候选 UI/API 版本、配置与档案对应起来，再决定哪些代码改动确有必要。可复用候选中已有且已验证的实现。[基线核对表](cross-model-review-resolution.md#baseline)

<a id="identity"></a>
## 登录、深链接与发出请求的时机

**DR-001 推荐让 SPA 成为唯一登录发起方。** 当前工作树的八条业务路由均直接放行，Git 基线的同八条路由曾使用 OIDC 自动登录守卫。根组件用 `checkAuth()` 处理认证结果，将访问令牌和账号放入应用服务。超时页的 Login 只导航到根路由。仓库有可复用的 OIDC 流程，尚缺部署网关向 SPA 交付可验证身份及 API 授权的证据。[业务与回调路由](../../src/app/app-routing.module.ts#L13) · [应用启动](../../src/app/app.component.ts#L20) · [Login 按钮](../../src/app/components/logout/logout.component.ts#L12) · [OIDC 配置加载](../../src/app/auth/auth-config-http.module.ts#L16)

1. 发布方用独立于版本响应的 QA 发布清单确定预期 API 源、环境、发行方、客户端、回调和 API 受众。公开的精确版本 GET 须返回预期环境及有效版本。缺失、未知或返回另一个有效环境时停止身份初始化并显示配置错误。当前未知值会落入生产配置，必须在候选环境验证这个分支。[版本选择](../../src/app/service/config.service.ts#L23) · [版本端点](../../src/app/data/constants.ts)
2. 在载入匹配的 OIDC 配置后，由已安装的 `angular-auth-oidc-client` 19.0.2 的 `autoLoginPartialRoutesGuard` 管理业务路由。Login 进入待恢复的受保护路由，由同一入口发起登录。保留可匿名处理的 `/auth` 回调、`/logout`、`/unauthorized`、`/forbidden`。启动与回调使用一个认证结果来源，在身份未定时只显示公共页面或等待态。保存一次由路由解析并校验为站内的返回地址，回调完成后恢复同一记录、查询和片段，保留合法编码并消费该地址。用全新配置文件验证整个往返。[QA 回调配置](../../src/app/auth/auth-config.qa.ts#L8) · [应用外壳](../../src/app/app.component.html) · [库的路由守卫](https://www.angular-auth-oidc-client.com/docs/documentation/auto-login)
3. 由 OIDC 库确认登录，使用获准发行方及稳定主体区分账号。受保护操作还需当前会话持有为目录 API 签发的可用访问令牌。资源服务器验证令牌、受众及操作权限。展示名、`samaccountname` 和表格角色只作业务字段。明确退出时立即使本地会话失效，清理目录数据、历史显示、照片和待交付文件，并执行身份方注册的注销流程。回退、刷新或另一标签页均应反映退出。无权的已登录用户收到真实 403，未认证请求在 API 边界收到 401。[本地身份服务](../../src/app/service/auth.service.ts) · [退出接口](https://www.angular-auth-oidc-client.com/docs/documentation/login-logout)

**CM-004 的三个地址有不同的使用者。** 登录成功后的默认页 `postLoginRoute` 是给 Angular Router 的站内路径，例如 `/`。身份提供方使用的登录回调 `redirectUrl` 与退出回跳 `postLogoutRedirectUri` 均取自当前环境获准且精确登记的绝对 HTTPS 地址，保留真实部署的应用路径。当前配置前者为应用源加 `/auth`，退出值却原样使用 `/logout`，默认登录页反而被拼上源。已安装库会将默认页交给 `navigateByUrl()`，将退出地址原样写入提供方请求。分别验有、无保存深链接的登录回调，以及显式注销与回到退出页。已到期提示页的 Login 保持重新进入登录流程，其加载本身不再次触发注销。[配置工厂](../../src/app/auth/auth-config-http.module.ts#L15) · [QA 路径](../../src/app/auth/auth-config.qa.ts#L8) · [OIDC 退出登记规则](https://openid.net/specs/openid-connect-rpinitiated-1_0.html#RedirectionAfterLogout)

**可替代的网关方案。** 若身份与发布方要求网关发起登录，由其提供唯一发起方、回调、退出归属，以及受支持的网关到 SPA 身份与 API 授权交接契约。须在 QA 展示同一深链接回跳、SPA 可识别的已验证账号和授权 API 的允许/拒绝结果。网关能展示页面或持有自身 Cookie 仅能证明网关环节。切换到网关设计前应核实整条链路，防止双重重定向。实际登录发起方由身份与发布方签认，并在受管 QA 验证身份交接。[DR-006 验证条件](validation-plan.md#dr006)

**R2-02 要在发出请求之前检查会话。** 当前自定义拦截器等待共享令牌，最多轮询 20 次，每次 50 ms，然后调用下游。受保护请求应在进入时绑定已验证的发行方、主体和会话代次，只允许等候本次会话的短暂续期。账号退出、切换、重新登录或授权会话确认失效时作废等待，即使随后又是同一账号。紧接最终发送前复核代次与令牌，发往已批准的 HTTPS 源（含端口）及 API 路径边界。只有精确公开版本 GET 等已定义公共流程能匿名进行。旧请求的下游调用为零，新账号需发起自己的操作。同会话续期只发送一次。两个已注册的授权拦截器在同一最终请求上验证，拒绝结果继续由服务器决定。[共享令牌轮询](../../src/app/interceptor/oidc.authorization.interceptor.ts#L18) · [拦截器注册](../../src/app/app.module.ts#L85) · [验证方法](validation-plan.md#dispatch)

**历史与响应。** 已验证的发行方或租户与稳定账号划分历史分区，业务上下文再带会话代次。只保存历史页获准显示及导航所需字段，每类按最近顺序去重并保留十条。升级时定向清理无主的 `user`、`group` 两个旧键。退出、失效或切换及时清空各标签页的显示并拒绝晚到写入，同账号再次登录后的保留期由终端和数据负责人签认。搜索、详情、错误、文件名及交付均带账号、查询或实体上下文。相同上下文修改筛选时保留点击快照，切换群组、角色、账号或离页则作废。取消订阅之外还要核对异步副作用的归属。[历史读取](../../src/app/components/home-view/home-view.component.ts#L116) · [存储写入](../../src/app/service/local-storage.service.ts#L17) · [快照用例](../../src/app/components/common/user-table/user-table-export.spec.ts#L115) · [历史验证](validation-plan.md#dr003)

会话失效时也要清空 `UserService.loginUser` 和导航持有的 `profile.loginUser`。迟到的旧资料读取在写入两处状态前检查代次。导航身份、头像和“本人资料”判断只有当前身份有效时才可展示。切换账号后不沿用旧值，即使身份提供方后来为同一人建立新会话。[服务写入](../../src/app/service/user.service.ts#L18) · [导航赋值](../../src/app/components/common/navigation-bar/navigation-bar.component.ts#L49) · [本人判断](../../src/app/components/user-view/user-view.component.ts#L111)

<a id="exports"></a>
## 群组角色导出契约与 P3

**DR-002 推荐由服务端逐次授权并生成筛选报表。** 保留现有按组与角色的完整导出 GET。推荐的筛选契约采用后端设计稿中的 `POST /api/v1.0/groups/{email}/export?role=…`，JSON 的 `userIds` 承载点击时所有匹配页的稳定人员标识。接口版本、字段和比较规则须由 API 与数据负责人签认。目前客户端实际使用通用标签 GET 加本地工作簿，模拟测试明确要求 POST 返回 404。候选服务是否提供此接口仍待 API 方核实。[当前两条导出路径](../../src/app/components/common/user-table/user-table.component.ts#L259) · [客户端服务](../../src/app/service/group-members-export.service.ts) · [拟议协议](../../group_filtered_excel_export_backend_design.md#L23) · [模拟契约](../../mock-server/group-members-export.test.js#L38)

**CM-002 的接口与策略要分别核实。** API 方先提供目标版本的实际控制器/授权策略或等价的发布契约，并说明 GET 与筛选路径。如果已有组与角色范围的 POST，优先复用，只处理与签认契约的差距。现有模拟结果只能说明本地客户端契约。数据方与 API 方共同签明读取是否包含导出权、授权粒度、两类群组的权威总人数来源、稳定人员标识、文件保护及允许交付目的地。仅凭接口存在、通用 API scope 或工作簿含分类属性均不足以认定这些条件已满足。[本地两条导出分支](../../src/app/components/common/user-table/user-table.component.ts#L259) · [后端草案](../../group_filtered_excel_export_backend_design.md#L23)

| 签认内容 | 推荐契约及验收边界 |
| --- | --- |
| 授权与边界 | 服务端逐次确认调用者对目标组、角色及导出操作的权限。五种角色为 `owner`、`moderator`、`permittedsender`、`member`、`admin`。以服务端权威群组总成员数判断，199、200 可在其余条件满足时导出，201 即使只选一行也拒绝。UI 用可得的组总人数控制入口和点击，已知超过 200、空选或正在生成时没有可重复执行的导出操作。最终授权仍由签认契约执行。 |
| 选中行与一致性 | 使用后端保证覆盖所有可导出人员类型的唯一标识。按约定规则去重，逐一验证仍在该组且具有该角色，输出精确对应点击集合，顺序按签认的报表规则可复核。空选停止。缺标识、无法解析或成员归属已变时整单失败并提示刷新。现有测试允许没有人员标识的本地导出，故需先证明字段覆盖或提供经批准的等价稳定键。不得静默丢行、扩展整组或自行以 MSID 代替。[兼容用例](../../src/app/components/common/user-table/user-table-export.spec.ts#L80) |
| 文件与交付 | GET 与签认的筛选路径沿用列、文件名、文本值和行集口径，统一执行所需分类、加密或使用权，并核准接收应用。保护要求由数据负责人逐项写明。自定义标签属性本身只能证明元数据。仅在成功状态、契约 MIME 和对应文件结构均通过且上下文有效时允许保存。加密格式按其认可的封装与获准应用的实际打开结果验证。空体、HTML、JSON、拒绝或必需标签缺失均无文件。[工作簿属性](../../src/app/data/excel-label.ts) |

P3 分别对 COD 与 Global 群组验证 GET 与获批的筛选路径，并区分请求体 ID 数量上限、目录查询/展开上限和群组的 200 人业务上限。报告数恰为 200 且服务省略 Members 时，UI 说明分支与服务侧真实行集分别取证。服务应按签认契约生成完整结果或返回明确失败。省略的关系数据不能被解释成一次成功的空报表。未认证、无权和业务超限各有可区分的 API 错误。一次失败只产生一次用户提示，文件数为零。[角色模板](../../src/app/components/group-view/group-view.component.html#L214) · [P3 服务与文件验证](validation-plan.md#p3)

可选的本地生成方式沿用现有实现，兼容缺少人员 ID 的行，但通用标签响应不携带群组或角色。选择它需 API 和数据负责人书面接受源数据授权与导出授权的关系，给出权威人数限制、分类/保护和终端交付的等价证据。一次用户操作只走获批契约，失败显示可重试错误。服务端选项增加接口和标识依赖。本地选项的逐次授权、保护和撤权可验证性决定其能否采用。DR-002 仍阻塞发布。解除条件为负责人签认契约，并在部署服务完成允许、拒绝和实际文件保护验收。[第二轮意见](design-review-round-2.md) · [导出验证](validation-plan.md#p3)

**R2-03 以实际可操作的表定义 P3。** 以下各表均在有数据时出现。测试夹具须能分别走到每个入口。[角色模板](../../src/app/components/group-view/group-view.component.html#L189)

| 角色表 | 无筛选导出 | 有筛选导出 |
| --- | --- | --- |
| Members、Permitted Senders | 各自执行，核对整份角色行集 | 各自执行单项和组合筛选，核对点击时跨页的精确行集 |
| Owners、Moderators、Admins | 三个入口分别执行 | 当前页面没有该控件 |
| Members 恰报 200 且人员列表缺失或为空 | 显示人数说明，Members 表及其导出入口均不存在 | 同一页面上其他已加载角色仍按其规则验收 |

在服务边界单独用权威人数 199/200/201、允许与拒绝账号覆盖全部五种角色。服务级用例与页面能否出现某个按钮相互独立。普通人员导出仍按全部匹配行跨页、上限 200。普通群组导出仍取完整输入数组，桌面与手机都保留该范围。在最旧设备单独衡量最大普通群组报表。两个普通报表沿用原有列、文件名与文本值规则。[Members 说明条件](../../src/app/components/group-view/group-view.component.html#L231) · [界面人数来源](../../src/app/components/group-view/group-view.component.ts#L54) · [普通群组导出](../../src/app/components/common/group-table/group-table.component.ts#L166)

<a id="groups"></a>
## 群组身份、角色主体和 Owners 计数

**DR-009 推荐以下三条数据约定一起版本化。** 目录、API、产品及报表数据负责人用有代表性的记录签认后，才能实施对应的聚合与导出映射。现有模型的 `Mail`、`DistinguishedName`、`MyRoles` 都可缺失。资料页目前按显示名合并，表格按邮箱跟踪，工作簿和表格采用不同的 Owners 计数。[模型](../../src/app/data/mail-group.ts#L12) · [角色字段](../../src/app/data/mail-group-full.ts#L13) · [资料聚合](../../src/app/components/user-view/user-view.component.ts#L115)

| 数据项 | 建议的统一规则 | 缺省、兼容与验收 |
| --- | --- | --- |
| 群组身份 | 对现有 DTO，推荐签认的键为“目录命名空间 + 目录返回的主邮箱”。须确认该范围内的唯一性、大小写、别名和改名映射。若主邮箱不能满足该保证，改用由目录提供映射的稳定对象键。DN 也须具备相同保证。跨来源只合并权威映射指向同一群组的记录。详情导航使用获准可路由的主标识。 | 同名不同址保留两行，已证实的别名或跨角色重复只保留一行。缺少可证实键时，各输入行在当前结果内保有独立跟踪键和内容。缺可路由标识时展示文本。避免按显示名、空键或猜测的别名合并。 |
| 角色主体 | 在被查看人的 Profile 中，分别从其 MemberOf、OwnerOf、ModeratorOf 取得 Member、Owner、Moderator，对同一群组及同一主体取并集。本人资料标“我的角色”，他人资料标“该用户的角色”。一般搜索的 `MyRoles` 仅在 API 证实它描述当前登录者时使用该含义。主体不明则显示未知。 | 筛选与显示读同一主体。保留现有 Member、Owner、空值及清除选项，已有资料能证实的 Moderator 可以显示。测试本人、他人、搜索三入口，不用界面角色授予导出权限。[角色筛选](../../src/app/pipes/filter-groups.pipe.ts#L58) |
| 所有者数量 | UI 与普通群组工作簿用同一投影。存在 `OwnersDN` 数组时取其长度，含空数组的 0。否则取 `Owners` 数组长度，含 0。两者均缺失时界面留空，推荐 Excel 的 `OwnersCount` 为空单元格。已知数量在 Excel 为数字。 | 测 `[]` 与非空后备数组并存、仅有后备数组、仅有空后备数组、两者均缺失。当前 Excel 将缺失 DN 一律写成 0，数据方需以既有消费工具核对空值兼容性。若工具强制数值，报表契约须明确版本或批准的兼容映射，再变更交付。[屏幕映射](../../src/app/components/common/group-table/group-table.component.html#L87) · [工作簿映射](../../src/app/components/common/group-table/group-table.component.ts#L174) |

<a id="photos"></a>
## 受保护照片、备注与会话隔离

**DR-007 / R2-01。** 根级照片服务按目标 MSID 与尺寸缓存，命中即重用，已启动的网络请求在视图关闭后仍可写入。全局 `releaseAll()` 会永久结束服务。头像与 256 像素预览都可能持有先前的展示引用。将正常换账号与服务最终销毁设为不同的生命周期。[查询与缓存](../../src/app/service/user-photo.service.ts#L59) · [活动请求](../../src/app/service/user-photo.service.ts#L145) · [销毁](../../src/app/service/user-photo.service.ts#L301) · [预览](../../src/app/components/user-view/user-view.component.ts#L152)

- 以已验证查看者的发行方、稳定主体、会话代次为外层边界，内部继续按目标与尺寸去重。沿用现有 LRU、寿命、可见优先、并发与缺图处理。同一会话内正常续期或旋转设备可以重用。同账号重新登录建立新代次。
- 身份失效、退出或切换时，立即使旧代次不可读，清空可见头像、关闭大图、释放视图引用，退休旧的正负缓存和排队任务。取消可取消的请求或转换。已启动任务在完成、写缓存和向视图发布前再次核对归属。按最后一个引用释放对象 URL 或编码内容，旧回调不能重建缓存。新查看者重新走受保护取图，HTTP 缓存也须按当前授权重新验证。
- 先在实际 QA 候选的全部生效 CSP 下，以受保护 JPEG 验证现有对象 URL。若策略允许且 48/256 两端均能解码并满足释放及内存标准，保留现有 `blob:` 表示。当前仓库的 `img-src` 列出 `'self' data: https:`，上轮同一合成图在该策略下对象 URL 失败、data URL 成功。若候选也拦截对象 URL，才验证已获准的内存 JPEG data URL，或另议受授权的同源图片交付。Base64 字符数约增加三分之一，整页峰值内存由最旧真机实测。两条路径均执行相同的会话隔离、重验证和引用清理，沿用严格脚本策略。[图片请求](../../src/app/service/user-photo.service.ts#L148) · [仓库 CSP](../../src/web.config#L41) · [选择及回退](validation-plan.md#dr007)
- 群组备注继续按 DR-005 直接使用 Angular 的 HTML 上下文净化，业务接受纯文本时使用插值。用样本核对换行、允许格式和链接。表格中目录字段以文本呈现。[备注绑定](../../src/app/components/group-view/group-view.component.html#L87) · [现有信任管道](../../src/app/pipes/safe-html.pipe.ts)

<a id="layout"></a>
## 宽表、筛选与 P2

标题、表级菜单和分页位于横滑区域外。表头、筛选和数据行位于同一张原生表，容器宽度受父布局约束。给需要横滑的区域提供可见焦点与来自表标题的可访问名称，允许键盘进入、横移并离开。联系人菜单如被末行或单行裁切，优先复用 ng-bootstrap 现有弹层挂到 `body`，关闭后回到该行触发器。真机定位仍失败才采用行内展开。每个触发器使用单一菜单控制器。筛选、菜单标识和焦点各由表实例持有。[人员表](../../src/app/components/common/user-table/user-table.component.html) · [群组表](../../src/app/components/common/group-table/group-table.component.html) · [原提案验收](proposal.md)

**R2-04 的通过标准必须同时覆盖几何、键盘和业务结果。** 两端从第 2 页逐项设置及清除每个现有文本和下拉筛选，再组合两个有已知交集的条件。比较有序记录标识、匹配总数、页码和列值。竖横屏切换、横滑、弹出及收起手机软键盘都保留选值与结果。用两个同时显示的角色表验证操作只影响本表，焦点回到各自触发器。320 CSS 像素下根元素 `scrollWidth ≤ clientWidth + 1px`，表内能到最后一列并操作，键盘可进入有名称的区域、横移并向前/后退出。桌面键鼠、手机触控、外接键盘和 VoiceOver 分别取证。[P2 可执行场景](validation-plan.md#p2)

保留每页 15 行，新查询或更改筛选回第 1 页，同上下文刷新时保留有效页码或下调至末页，空表回第 1 页。城市和楼宇选项基于当前数据集所有页。核对人员 Title、Division、MSID、Cost Center 及群组各列真实值。导航保留三字符门槛、500 ms、两类建议及两个“查看全部”，使用有类型的活动项处理单次 Enter、Esc 和输入法确认。详情、导出、No Texting 和电话入口可用键盘及触控操作。两处 Teams 链接对完整地址作一次查询值编码。历史与建议沿用各自列和筛选设置。[筛选用例](../../src/app/components/common/user-table/user-table-filter.spec.ts) · [导航键盘处理](../../src/app/components/common/navigation-bar/navigation-bar.component.ts#L120) · [Teams 与设备验证](validation-plan.md#dr011)

搜索建议在桌面有空间时沿用 800px 宽度，手机受可见视口和软键盘上方空间约束。保留 `showPeople`、`showOthers` 视图参数、完整搜索的 `EnableSizeLimit=false`、建议请求现有上限及空查询的历史入口。用一次模型变更更新筛选，覆盖粘贴和输入法确认，避免键盘事件读到上一个值。[建议模板](../../src/app/components/common/navigation-bar/navigation-bar.component.html#L39) · [完整搜索](../../src/app/components/home-view/home-view.component.ts#L91) · [服务参数](../../src/app/service/search.service.ts#L23)

**CM-003 的整页布局。** 在窄视口让品牌、搜索和身份入口换行并保持可达。群组四列元数据重排，例如窄屏一列、中宽两列、桌面四列。Profile 标签和值可分行，长邮箱、组名和电话号码可换行或完整读取，保留复制、联系及选项卡操作。一个页面保留可用的纵向滚动，表格承担自身的横向滚动。已使用的提示、弹层和照片预览依可视宽高收缩，长内容可纵向滚动，关闭按钮可达。具体断点和可用边距由 320–390 CSS 像素与桌面回归决定。仅裁切页面溢出会遮住操作。700px 的 `.modal-xmd` 在当前模板未发现使用，以真实触发的弹层验收。[全局样式](../../src/styles.css#L26) · [群组元数据](../../src/app/components/group-view/group-view.component.html#L86) · [Profile 联系行](../../src/app/components/profile-view/profile-view.component.html#L240) · [详情选项卡与预览](../../src/app/components/user-view/user-view.component.html#L52)

**CM-005 的筛选计算与重置。** 每张表在当前输入或实际筛选值变化时，用现有匹配规则得到一份有序、未分页的匹配行。计数、页数、页切片和依赖筛选的导出资格使用该结果。普通群组工作簿继续取完整源数组。城市/楼宇沿用现有全数据集候选规则，角色报表继续在点击时固化跨页快照。新数据、同一输入集合的有效内容刷新及获准的角色投影变化均应使派生结果失效，单看对象引用可能留下旧结果。以一次 `ngModelChange` 的实际值处理输入，保留 IME 提交语义。只在新查询、实体、角色或账号等业务上下文真正切换时重置筛选。同上下文导航事件、旋转及弹层开关保留状态。不引入新状态库。离开组件后释放订阅。[两种筛选管道](../../src/app/pipes/filter-groups.pipe.ts#L18) · [人员筛选](../../src/app/pipes/filter-users.pipe.ts#L21) · [路由事件](../../src/app/components/common/user-table/user-table.component.ts#L155) · [群组计数来源](../../src/app/components/common/group-table/group-table.component.ts#L108)

<a id="readiness"></a>
## 剩余签认、验证与发布条件

v4 在设计签批阶段列出了以下两项待办。整体设计已获用户批准，登录发起方、真实 QA 身份交接及筛选角色报表契约仍待相应负责人确认。发布方需将实测记录对应到候选 UI/API 版本和生效配置。 前轮已关闭的五项设计结论沿用原处置。[已关闭事项及其回归条件](review-resolution-round-2.md#evidence)

| 待完成事项 | 负责人 | 签认或验证所需的证据 |
| --- | --- | --- |
| DR-001 / DR-006 · 身份交接 | 身份、发布，QA 执行 | 选定唯一登录发起方。登记 QA 的 UI/API 源、身份环境、回调与退出地址。提供干净受管 iPhone Edge 与 Windows 11 Edge 的实测记录，证明原深链接可恢复、获准读取返回预期记录、未认证/无权读取得到约定的 401/403，以及明确退出后旧身份失效。 |
| DR-002 / CM-002 · 角色报表 | API、数据，终端管理确认交付目的地 | 一份有版本的契约，写清获准调用者与角色、COD/Global 的权威组总人数及 200/201 边界、缺失 ID/明细的处理、返回文件的保护要求与允许的应用。注明候选实现走哪一条路径。负责人签认契约，实际服务的允许/拒绝、文件内容和受管交付均通过后，方可解除发布阻塞。 |

| 时点 | 所需证据及负责人 |
| --- | --- |
| 原签批阶段的待补证据 | DR-006 保留验证计划的 A 类标识。身份与发布方须为 DR-001/006 提供登录责任签认及最小部署实证。API 与数据方须为 DR-002 提供唯一的版本化契约与保护要求。Jira 规划按这两个依赖的实际状态安排相关工作。 |
| 依赖实现前 | B 类 DR-003 由终端与数据方签认历史保留政策，QA 验证隔离原型。B 类 DR-007 由前端与终端方验证图片表示、会话隔离和最旧设备内存。目录、API、产品和报表方签认 DR-009 字段口径。 |
| 集成、候选包与发布 | P1 验证身份、请求、历史及真正退出。P2 验证筛选、交互、照片。P3 验证实际授权、保存及企业交付。P4 在同设备网络比较冷启动响应/首屏、筛选绘制与请求数，在最旧 iPhone 实测最大普通群组工作簿及打开。先签认数据规模及容差。C 类 DR-011 需真实输入设备和 Teams，C 类 DR-013 需三个可取回制品与 QA 恢复演练。两端结果均须符合已签契约。[完整验证次序](validation-plan.md) |

**CM-006 的交付拓扑。** 以发布清单和设备实际访问的 UI/API 源为准。同源时，API 路径和错误应先于 SPA fallback。独立 HTTPS 源时，端口参与源比较。若候选采用 443/8443，验受管网络、TLS 信任、批准的 UI 源、受保护请求的浏览器 CORS 预检及真实响应，并分别验证 UI 深链接和 API 错误响应。如果选定拓扑无法交付，发布方评估已授权的同源代理，再重验身份和数据边界。当前 CLI 明确将单独的 QA 构建设为关闭优化和 source map。以 `npm run build -- --configuration=qa,production` 创建本地优化 QA 对照时，QA 环境替换保留，脚本与样式压缩生效，`inlineCritical` 关闭。生产包使用自己的签认配置和制品标识。[环境配置](../../src/environments/environment.qa.ts) · [构建定义](../../angular.json#L65) · [验证计划](validation-plan.md#dr006)

部署回归沿用仓库生产构建的 `inlineCritical: false` 和打包策略 `script-src 'self'`。分别采集优化 QA 与实际交付的响应头、外部样式加载和冷缓存首屏，再比较耗时。代码库配置只说明候选输入，实际生产值以发布档案为准。[构建设置](../../angular.json#L67) · [IIS 策略](../../src/web.config#L41)

<a id="risks"></a>
## 已接受的风险与取舍

本次批准保留以下取舍及其剩余不确定性。各项风险沿用 v4 的验证和放行条件。

| 风险与取舍 | 控制与验收 |
| --- | --- |
| 手机上保留全部列需要横滑。长字段、末行菜单及软键盘可能遮挡操作，桌面测试无法覆盖实际触控和读屏行为。 | P2 在桌面和受管真机对照相同记录，核对末列可操作、焦点可返回、旋转后筛选保留。DR-011 验证 VoiceOver 和两个 Teams 入口的实际收件人。 |
| 缺少所有者证据的旧历史键在升级时退休，首次使用可能没有旧记录。身份切换时仍可能有迟到的读取、照片或文件。 | 按 DR-003、R2-01、R2-02 的会话边界，在两个账号及两标签页验证旧显示、写入、发送和保存均按设计失效。 |
| 保留现有照片表示取决于实际 CSP 与设备解码。改用内存 JPEG data URL 时，最旧 iPhone 的内存开销仍待测量。 | DR-007 用同一有效策略测试头像与预览、缺图、引用释放、账号切换和既定内存容差，再确定适用路径。 |
| 目录标识不足时保留独立行，可能显示相似记录。将未知 Owners 数量留空可能影响既有 Excel 消费工具。 | DR-009 以目录确认的键、角色主体及报表夹具核对显示、筛选、同名记录和下游导入。 |
| 普通群组导出保留完整输入，最大工作簿的生成及打开可能较慢。角色报表存在缺标识、成员变化、保护或受管交付失败的风险。 | P4 以预先签认的最大数据集及容差在最旧设备测量。角色报表按 DR-002/P3 验真实允许与拒绝、精确行集、文件保护和获准应用，失败时停止交付。 |
| 同一批本地输入的两次构建产生过不同的输出摘要。已审工作树、实际部署配置和可恢复制品的对应关系仍待发布方证明。 | DR-006 以候选环境的有效响应头和请求验证。DR-013 核对生产、QA 和回滚三份档案的摘要及匹配配置，并在隔离 QA 完成恢复演练。[制品与回滚验证](validation-plan.md#dr013) |
