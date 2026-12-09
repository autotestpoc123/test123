# Windows 11 与受管 iPhone Edge 目录应用适配设计 v3

2026-12-09 · 定向独立复审稿

**建议提交定向复审，暂缓整案批准。** 手机继续使用原生宽表，表内横滑，保留桌面在同一入口提供的全部列、筛选和操作。登录已有可落实的 SPA 方案，筛选角色报表已有推荐的服务端契约，两者仍需要相应负责人签认。用户已确认，筛选角色报表的契约继续作为发布阻塞项。[初步提案](proposal.md) · [第二轮评审](design-review-round-2.md) · [逐项处置](review-resolution-round-2.md) · [验证计划](validation-plan.md)

## 架构与兼容基线

共用现有 `AppModule`、路由、人员表、群组表、模板驱动筛选和 RxJS 服务。工作树锁定 Angular 21.2.25、TypeScript 5.9.3、RxJS 7.8.2、Bootstrap 5.3.8 和 ng-bootstrap 20.0.0。手机适配集中在容器宽度、操作入口和焦点。数据与导出的语义适用于两端。身份注册、API 扩展和企业数据保护由相应负责人另行授权。[项目配置](../../angular.json) · [依赖锁](../../package-lock.json) · [应用模块](../../src/app/app.module.ts)

<a id="identity"></a>
## 登录、深链接与发出请求的时机

**DR-001 推荐让 SPA 成为唯一登录发起方。** 当前工作树的八条业务路由均直接放行，Git 基线的同八条路由曾使用 OIDC 自动登录守卫。根组件用 `checkAuth()` 处理认证结果，将访问令牌和账号放入应用服务。超时页的 Login 只导航到根路由。仓库有可复用的 OIDC 流程，尚缺部署网关向 SPA 交付可验证身份及 API 授权的证据。[业务与回调路由](../../src/app/app-routing.module.ts#L13) · [应用启动](../../src/app/app.component.ts#L20) · [Login 按钮](../../src/app/components/logout/logout.component.ts#L12) · [OIDC 配置加载](../../src/app/auth/auth-config-http.module.ts#L16)

1. 发布方用独立于版本响应的 QA 发布清单确定预期 API 源、环境、发行方、客户端、回调和 API 受众。公开的精确版本 GET 须返回预期环境及有效版本。缺失、未知或返回另一个有效环境时停止身份初始化并显示配置错误。当前未知值会落入生产配置，必须在候选环境验证这个分支。[版本选择](../../src/app/service/config.service.ts#L23) · [版本端点](../../src/app/data/constants.ts)
2. 在载入匹配的 OIDC 配置后，由已安装的 `angular-auth-oidc-client` 19.0.2 的 `autoLoginPartialRoutesGuard` 管理业务路由。Login 进入待恢复的受保护路由，由同一入口发起登录。保留可匿名处理的 `/auth` 回调、`/logout`、`/unauthorized`、`/forbidden`。启动与回调使用一个认证结果来源，在身份未定时只显示公共页面或等待态。保存一次由路由解析并校验为站内的返回地址，回调完成后恢复同一记录、查询和片段，保留合法编码并消费该地址。用全新配置文件验证整个往返。[QA 回调配置](../../src/app/auth/auth-config.qa.ts#L8) · [应用外壳](../../src/app/app.component.html) · [库的路由守卫](https://www.angular-auth-oidc-client.com/docs/documentation/auto-login)
3. 由 OIDC 库确认登录，使用获准发行方及稳定主体区分账号。受保护操作还需当前会话持有为目录 API 签发的可用访问令牌。资源服务器验证令牌、受众及操作权限。展示名、`samaccountname` 和表格角色只作业务字段。明确退出时立即使本地会话失效，清理目录数据、历史显示、照片和待交付文件，并执行身份方注册的注销流程。回退、刷新或另一标签页均应反映退出。无权的已登录用户收到真实 403，未认证请求在 API 边界收到 401。[本地身份服务](../../src/app/service/auth.service.ts) · [退出接口](https://www.angular-auth-oidc-client.com/docs/documentation/login-logout)

**可替代的网关方案。** 若身份与发布方要求网关发起登录，由其提供唯一发起方、回调、退出归属，以及受支持的网关到 SPA 身份与 API 授权交接契约。须在 QA 展示同一深链接回跳、SPA 可识别的已验证账号和授权 API 的允许/拒绝结果。网关能展示页面或持有自身 Cookie 仅能证明网关环节。切换到网关设计前应核实整条链路，防止双重重定向。两种方案都以 [DR-006 的审批前验证](validation-plan.md#dr006) 和身份方签认为审批依据。

**R2-02 要在发出请求之前检查会话。** 当前自定义拦截器等待共享令牌，最多轮询 20 次，每次 50 ms，然后调用下游。受保护请求应在进入时绑定已验证的发行方、主体和会话代次，只允许等候本次会话的短暂续期。账号退出、切换、重新登录或授权会话确认失效时作废等待，即使随后又是同一账号。紧接最终发送前复核代次与令牌，发往已批准的 HTTPS 源（含端口）及 API 路径边界。只有精确公开版本 GET 等已定义公共流程能匿名进行。旧请求的下游调用为零，新账号需发起自己的操作。同会话续期只发送一次。两个已注册的授权拦截器在同一最终请求上验证，拒绝结果继续由服务器决定。[共享令牌轮询](../../src/app/interceptor/oidc.authorization.interceptor.ts#L18) · [拦截器注册](../../src/app/app.module.ts#L85) · [验证方法](validation-plan.md#dispatch)

**历史与响应。** 已验证的发行方或租户与稳定账号划分历史分区，业务上下文再带会话代次。只保存历史页获准显示及导航所需字段，每类按最近顺序去重并保留十条。升级时定向清理无主的 `user`、`group` 两个旧键。退出、失效或切换及时清空各标签页的显示并拒绝晚到写入，同账号再次登录后的保留期由终端和数据负责人签认。搜索、详情、错误、文件名及交付均带账号、查询或实体上下文。相同上下文修改筛选时保留点击快照，切换群组、角色、账号或离页则作废。取消订阅之外还要核对异步副作用的归属。[历史读取](../../src/app/components/home-view/home-view.component.ts#L116) · [存储写入](../../src/app/service/local-storage.service.ts#L17) · [快照用例](../../src/app/components/common/user-table/user-table-export.spec.ts#L115) · [历史验证](validation-plan.md#dr003)

<a id="exports"></a>
## 群组角色导出契约与 P3

**DR-002 推荐由服务端逐次授权并生成筛选报表。** 保留现有按组与角色的完整导出 GET。推荐的筛选契约采用后端设计稿中的 `POST /api/v1.0/groups/{email}/export?role=…`，JSON 的 `userIds` 承载点击时所有匹配页的稳定人员标识。接口版本、字段和比较规则须由 API 与数据负责人签认。目前客户端实际使用通用标签 GET 加本地工作簿，模拟测试明确要求 POST 返回 404。推荐接口属于待批设计。[当前两条导出路径](../../src/app/components/common/user-table/user-table.component.ts#L259) · [客户端服务](../../src/app/service/group-members-export.service.ts) · [拟议协议](../../group_filtered_excel_export_backend_design.md#L23) · [模拟契约](../../mock-server/group-members-export.test.js#L38)

| 签认内容 | 推荐契约及验收边界 |
| --- | --- |
| 授权与边界 | 服务端逐次确认调用者对目标组、角色及导出操作的权限。五种角色为 `owner`、`moderator`、`permittedsender`、`member`、`admin`。以服务端权威群组总成员数判断，199、200 可在其余条件满足时导出，201 即使只选一行也拒绝。UI 用可得的组总人数控制入口和点击，已知超过 200、空选或正在生成时没有可重复执行的导出操作。最终授权仍由签认契约执行。 |
| 选中行与一致性 | 使用后端保证覆盖所有可导出人员类型的唯一标识。按约定规则去重，逐一验证仍在该组且具有该角色，输出精确对应点击集合，顺序按签认的报表规则可复核。空选停止。缺标识、无法解析或成员归属已变时整单失败并提示刷新。现有测试允许没有人员标识的本地导出，故需先证明字段覆盖或提供经批准的等价稳定键。不得静默丢行、扩展整组或自行以 MSID 代替。[兼容用例](../../src/app/components/common/user-table/user-table-export.spec.ts#L80) |
| 文件与交付 | GET 与签认的筛选路径沿用列、文件名、文本值和行集口径，统一执行所需分类、加密或使用权，并核准接收应用。保护要求由数据负责人逐项写明。自定义标签属性本身只能证明元数据。仅在成功状态、契约 MIME 和对应文件结构均通过且上下文有效时允许保存。加密格式按其认可的封装与获准应用的实际打开结果验证。空体、HTML、JSON、拒绝或必需标签缺失均无文件。[工作簿属性](../../src/app/data/excel-label.ts) |

可选的本地生成方式沿用现有实现，兼容缺少人员 ID 的行，但通用标签响应不携带群组或角色。选择它需 API 和数据负责人书面接受源数据授权与导出授权的关系，给出权威人数限制、分类/保护和终端交付的等价证据。一次用户操作只走获批契约，失败显示可重试错误。服务端选项增加接口和标识依赖。本地选项的逐次授权、保护和撤权可验证性决定其能否采用。正式签认前保留 DR-002 为整体批准及发布阻塞。签认后仍须在部署服务完成允许、拒绝和实际文件保护验收。[第二轮意见](design-review-round-2.md) · [导出验证](validation-plan.md#p3)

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
- 首选在现有 CSP 下验证受保护 JPEG，经类型及内容检查后以允许的图片 data URL 供解码，限内存使用。历史桌面合成图对照为 data URL 成功、对象 URL 失败。真机评估见 DR-007。若内存或策略不满足，评估受授权的同源交付或经安全方单独审批的图片策略。脚本策略沿用严格基线。[图片请求](../../src/app/service/user-photo.service.ts#L148) · [打包 CSP](../../src/web.config#L41) · [验证及回退](validation-plan.md#dr007)
- 群组备注继续按 DR-005 直接使用 Angular 的 HTML 上下文净化，业务接受纯文本时使用插值。用样本核对换行、允许格式和链接。表格中目录字段以文本呈现。[备注绑定](../../src/app/components/group-view/group-view.component.html#L87) · [现有信任管道](../../src/app/pipes/safe-html.pipe.ts)

<a id="layout"></a>
## 宽表、筛选与 P2

标题、表级菜单和分页位于横滑区域外。表头、筛选和数据行位于同一张原生表，容器宽度受父布局约束。给需要横滑的区域提供可见焦点与来自表标题的可访问名称，允许键盘进入、横移并离开。联系人菜单如被末行或单行裁切，优先复用 ng-bootstrap 现有弹层挂到 `body`，关闭后回到该行触发器。真机定位仍失败才采用行内展开。每个触发器使用单一菜单控制器。筛选、菜单标识和焦点各由表实例持有。[人员表](../../src/app/components/common/user-table/user-table.component.html) · [群组表](../../src/app/components/common/group-table/group-table.component.html) · [原提案验收](proposal.md)

**R2-04 的通过标准必须同时覆盖几何、键盘和业务结果。** 两端从第 2 页逐项设置及清除每个现有文本和下拉筛选，再组合两个有已知交集的条件。比较有序记录标识、匹配总数、页码和列值。竖横屏切换、横滑、弹出及收起手机软键盘都保留选值与结果。用两个同时显示的角色表验证操作只影响本表，焦点回到各自触发器。320 CSS 像素下根元素 `scrollWidth ≤ clientWidth + 1px`，表内能到最后一列并操作，键盘可进入有名称的区域、横移并向前/后退出。桌面键鼠、手机触控、外接键盘和 VoiceOver 分别取证。[P2 可执行场景](validation-plan.md#p2)

保留每页 15 行，新查询或更改筛选回第 1 页，同上下文刷新时保留有效页码或下调至末页，空表回第 1 页。城市和楼宇选项基于当前数据集所有页。核对人员 Title、Division、MSID、Cost Center 及群组各列真实值。导航保留三字符门槛、500 ms、两类建议及两个“查看全部”，使用有类型的活动项处理单次 Enter、Esc 和输入法确认。详情、导出、No Texting 和电话入口可用键盘及触控操作。两处 Teams 链接对完整地址作一次查询值编码。历史与建议沿用各自列和筛选设置。[筛选用例](../../src/app/components/common/user-table/user-table-filter.spec.ts) · [导航键盘处理](../../src/app/components/common/navigation-bar/navigation-bar.component.ts#L120) · [Teams 与设备验证](validation-plan.md#dr011)

搜索建议在桌面有空间时沿用 800px 宽度，手机受可见视口和软键盘上方空间约束。保留 `showPeople`、`showOthers` 视图参数、完整搜索的 `EnableSizeLimit=false`、建议请求现有上限及空查询的历史入口。用一次模型变更更新筛选，覆盖粘贴和输入法确认，避免键盘事件读到上一个值。[建议模板](../../src/app/components/common/navigation-bar/navigation-bar.component.html#L39) · [完整搜索](../../src/app/components/home-view/home-view.component.ts#L91) · [服务参数](../../src/app/service/search.service.ts#L23)

<a id="readiness"></a>
## 审批、验证与发布条件

| 时点 | 所需证据及负责人 |
| --- | --- |
| 整案设计批准前 | 身份与发布方签认 DR-001 的单一登录发起方和交接，并通过 DR-006 的最小部署验证。API 与数据方签认 DR-002 唯一版本化契约及保护要求。当前可复审表格和各项设计约束。 |
| 依赖实现前 | 终端与数据方签认 DR-003 历史保留政策，QA 验证隔离原型。前端与终端方验证 DR-007 图片表示、会话隔离和最旧设备内存。目录、API、产品和报表方签认 DR-009 字段口径。 |
| 集成、候选包与发布 | P1 验证身份、请求、历史及真正退出。P2 验证筛选、交互、照片。P3 验证实际授权、保存及企业交付。P4 在同设备网络比较冷启动响应/首屏、筛选绘制与请求数，在最旧 iPhone 实测最大普通群组工作簿及打开。先签认数据规模及容差。DR-011 需真实输入设备和 Teams，DR-013 需三个可取回制品与 QA 恢复演练。两端结果均须符合已签契约。[完整验证次序](validation-plan.md) |

部署回归沿用仓库生产构建的 `inlineCritical: false` 和打包策略 `script-src 'self'`。分别采集优化 QA 与实际交付的响应头、外部样式加载和冷缓存首屏，再比较耗时。代码库配置只说明候选输入，实际生产值以发布档案为准。[构建设置](../../angular.json#L67) · [IIS 策略](../../src/web.config#L41)

第二轮的五项 Closed 继续沿用其设计及验收标准。对照与回滚基线取自实际部署档案。两轮本地构建的输入摘要相同、输出摘要不同，尚缺差异成因和可恢复发布包的实际编号。本轮的工作树和针对性验证结果记录在处置矩阵中。[Closed 项与实测记录](review-resolution-round-2.md#evidence) · [制品验证](validation-plan.md#dr013)
