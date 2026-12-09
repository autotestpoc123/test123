# Windows 11 与受管 iPhone Edge 目录应用适配设计 v2

2026-12-09 · 待独立复审。适用范围为现有 Angular 目录应用。评审基于工作树及其未提交内容。[初步提案](../../proposal.md) · [v1 设计](validated-design.md) · [独立评审](design-review-round-1.md) · [逐项处置矩阵](review-resolution-round-1.md)

**方案继续采用一张原生宽表，手机只在表格区域横滑，保留当前页面提供的全部列和筛选。** Windows 11 Edge 与 iPhone Edge 共用路由、组件、筛选规则和后端契约。Angular 21.2.25、TypeScript 5.9.3、Bootstrap 5.3.8、ng-bootstrap 20.0.0 和 ngx-bootstrap 21.2.2 均沿用工作区版本。[版本锁](../../package-lock.json) · [应用模块](../../src/app/app.module.ts)

本轮增加了两项发布前提。身份团队须证明全新会话能启动登录并返回原记录。**用户已确认，筛选后的群组角色报表尚无负责人批准的导出契约，继续作为发布阻塞项。** 前端展示修正可独立评审。涉及身份提供方、后端接口、企业数据保护或生产配置的变更，由对应负责人另行授权。

## 本轮的主要变化

| 领域 | 对 v1 的修订 |
| --- | --- |
| 身份与数据边界 | 明确登录发起方、账号切换后的历史隔离、授权头的目标源和群组备注的渲染方式。 |
| 结果正确性 | 将表格状态绑定到当前查询、账号和实体。补齐同名群组、所有者计数、数据缩小后的页码和过期导出。 |
| 移动交互 | 覆盖群组键盘建议、可访问的导出入口、Teams 实际收件人，以及头像与大图能否解码。 |
| 导出与发布 | 区分三类报表的行集、授权及标签。增加普通群组最大工作簿实测，并区分本地验证制品、QA 候选和可回滚制品。 |

<a id="layout"></a>
## 1. 布局、筛选与操作入口

人员表和群组表使用受父级宽度约束的横向滚动容器。表头、筛选和数据行在同一张表中同步移动，标题、表级菜单和分页留在外部。页外内容按视口重排。人员 Contact 的电话菜单在行内触发，须在单行、末行及最右列测试裁切。若现有菜单被裁切，优先使用已安装的 ng-bootstrap 将弹层挂到 `body` 并还原焦点。单个触发器只由一个组件库控制。若真机上仍无法可靠定位，再评估行内展开。独立手机卡片需要维护第二份列映射和筛选界面，和已定方案不符。[人员表](../../src/app/components/common/user-table/user-table.component.html#L187) · [群组表](../../src/app/components/common/group-table/group-table.component.html#L35) · [根布局](../../src/styles.css#L26) · [Bootstrap 响应式表格](https://getbootstrap.com/docs/5.3/content/tables/#responsive-tables)

- **列与筛选。** 人员 Title、Division、MSID 和 Cost Center 分别绑定业务字段。群组表的名称、描述、角色、所有者数量及操作各有对应单元格。以一次 `ngModelChange` 接收实际值并更新筛选，覆盖粘贴、清除和输入法确认。城市、楼宇候选来自当前数据集的所有页，按现有规则排序。刷新候选时保留仍有效的选择。横滑、旋转和键盘收起不重建表。搜索、历史、建议及各角色表继续使用各自的列与筛选配置。[人员模板](../../src/app/components/common/user-table/user-table.component.html#L150) · [筛选回归用例](../../src/app/components/common/user-table/user-table-filter.spec.ts)
- **页码（DR-010）。** 匹配行、总数和页数使用同一份未分页结果，每页沿用 15 行。新查询或用户更改筛选回到第 1 页。同一上下文刷新数据时保留仍有效的页码，超出末页则下调至末页，空集回到第 1 页。人员和群组都在隐藏分页器前完成校正。群组采用与人员表相当的短页码窗口，保留首末页和翻页能力。在 320 CSS 像素宽时，分页按钮、焦点轮廓和末页都可到达。[群组输入](../../src/app/components/common/group-table/group-table.component.ts#L99) · [群组分页](../../src/app/components/common/group-table/group-table.component.html#L123) · [人员分页](../../src/app/components/common/user-table/user-table.component.html#L232)
- **搜索建议与键盘（DR-011）。** 重排固定 200px 品牌区及搜索区，并约束实际弹窗在视口及软键盘上方的可用空间。桌面有空间时保留 800px 面板。保留 3 字符门槛、500ms 等待、每类现有显示上限与两个“查看全部”入口。仅为实际展示的人员和群组维护一个带类型的活动选项，支持方向键、Enter、Esc、触摸及 VoiceOver。无活动项时 Enter 按原行为进入完整搜索，Tab 保持正常焦点顺序。输入法候选确认不触发两次提交。[导航模板](../../src/app/components/common/navigation-bar/navigation-bar.component.html#L19) · [现有键盘处理](../../src/app/components/common/navigation-bar/navigation-bar.component.ts#L120)
- **详情和联系操作（DR-011）。** 人员详情使用可聚焦的链接。导出、行内菜单及 No Texting 提示有可访问名称，图片图标可作装饰，实际按钮供点击、键盘及读屏操作。保留桌面悬停、关闭弹层后焦点返回及另页打开群组。表格和 Profile 中的 Teams 链接都把完整邮箱作为单个 `users` 查询值编码一次。保留已部署的协议与目录 ID 校验。企业电话、邮件或 Teams 客户端未安装时仍可读联系信息。[人员操作](../../src/app/components/common/user-table/user-table.component.html#L19) · [Profile 联系入口](../../src/app/components/profile-view/profile-view.component.html#L272) · [目录 ID 校验](../../src/app/data/id-validation.ts)

<a id="session"></a>
## 2. 登录、最近查看及请求边界

**登录责任（DR-001）。** 已核对的基线有 8 条路由使用自动登录守卫，工作树中这 8 条均直接放行。应用启动调用 `checkAuth()`，超时页的 Login 只导航到首页。发布与身份团队需选定唯一的登录发起方。若网关负责，应提供干净 Edge 配置文件访问深链接、回调后到达同一记录、真实退出和授权拒绝的 QA 证据。若由 SPA 负责，应另行批准在受保护路由使用库支持的守卫或显式登录入口。回跳仅接受站内相对路由，保留合法路径段、查询和片段，回调、退出和错误页保持可达。退出须结束应用授权会话、清除应用持有的身份状态，再由约定的登录方处理注销。仅访问超时页不足以验证退出。网关与 SPA 同时发起登录易造成循环。无权账号应得到 API 的真实拒绝，UI 路由不决定数据权限。[路由](../../src/app/app-routing.module.ts#L13) · [启动](../../src/app/app.component.ts#L20) · [登录按钮](../../src/app/components/logout/logout.component.ts#L12) · [OIDC 登录与退出](https://www.angular-auth-oidc-client.com/docs/documentation/login-logout)

**最近查看（DR-003）。** 确认身份后才允许读写历史。以已验证的租户或发行方和稳定账号标识分区，保留原有最近顺序、去重及每类 10 条上限。只存历史页面已获准显示和导航所需的字段，排除完整成员资料及与显示无关的嵌套对象。旧 `user`、`group` 键没有所有者证据，建议只清理这两个应用键，首次升级允许历史为空。退出、失效、换账号时先清除界面中的旧数据并拒绝旧会话的晚到写入，再按企业保留政策清理对应分区。回调和错误页仍可显示。多标签页和跨账号不得出现旧记录闪现。是否允许原账号再次登录后保留历史，由终端与数据负责人确认。[历史存储](../../src/app/service/local-storage.service.ts#L17) · [历史读取](../../src/app/components/home-view/home-view.component.ts#L116) · [应用外壳](../../src/app/app.component.html)

**令牌目标（DR-004）。** 对绝对和相对请求均解析有效 URL，只向配置已批准的 HTTPS API 源及完整 API 路径边界发送 API 令牌。源包含协议、主机及端口。精确豁免公共版本读取方法与路径，兼容配置中的末尾斜杠。版本字样出现在查询或其他路径时沿用该端点本身的鉴权规则。核对同时注册的库拦截器和自定义拦截器，使用同一授权边界。单元验证使用模拟处理器及占位值，核对合法 API、版本端点、同源非 API 和未获批的源。日志及验收附件只记录是否携带授权头。[拦截器](../../src/app/interceptor/oidc.authorization.interceptor.ts#L18) · [注册顺序](../../src/app/app.module.ts#L85) · [实际 API 路径](../../src/app/data/constants.ts)

<a id="rendering"></a>
## 3. 群组备注与目录照片

- **备注（DR-005）。** 工作树把 API 返回的备注标记为受信 HTML。建议在该绑定处传入普通字符串，让 Angular 按 HTML 上下文净化。业务只需要文本时可使用插值。用既有业务样例确定需保留的换行、强调及获准链接，核对不支持的内容被清理。需要严格的业务链接目的地限制时另作明确规则。安全格式被剥离属于兼容风险，不能用恢复整段信任解决。[群组备注](../../src/app/components/group-view/group-view.component.html#L87) · [现有信任管道](../../src/app/pipes/safe-html.pipe.ts#L11) · [Angular 安全指南](https://angular.dev/best-practices/security)
- **照片（DR-007）。** 现有受保护图片由 HttpClient 下载，生成 `blob:` URL，同时供头像与预览使用。打包的 `img-src` 为 `'self' data: https:`。本轮用同一张合成 JPEG 和打包策略在桌面 Edge 158 复核，对象 URL 加载失败，data URL 成功解码为 2 × 3。部署响应头、完整页面与 iPhone 上的行为仍须实测。优先保留已批准策略及带授权的取图通道。若候选策略确实拦截对象 URL，首选验证只将服务端返回、类型与内容检查通过的 JPEG 转为策略允许的图片 data URL。沿用尺寸、缓存寿命、并发去重、缺图占位和页面销毁清理。data URL 增加编码与内存开销，须在最旧设备验证，且仅在内存保留。若成本不达标，交安全及发布负责人评估经授权的同源图片交付或仅限图片的策略调整。直接使用图片地址前须证明其访问方式适用于受保护端点。保持脚本策略及令牌边界。[图片服务](../../src/app/service/user-photo.service.ts#L148) · [头像](../../src/app/components/common/user-avatar/user-avatar.component.html#L5) · [预览](../../src/app/components/user-view/user-view.component.html#L107) · [IIS 策略](../../src/web.config#L41)

<a id="results"></a>
## 4. 当前结果、群组身份及列值

**请求结果归属（DR-008）。** 完整搜索由当前路由参数驱动，保留 People、Groups 视图参数、空查询历史和现有 `EnableSizeLimit` 语义。在路由复用时切换到最新查询或实体，清除旧可导出状态，只有当前账号及请求的结果或错误能更新界面。数据、查询名及文件名一起确认后才开放导出。群组详情在参数变化及离开时结束旧路由和 HTTP 订阅，可使用现有 RxJS `switchMap` 与 Angular 销毁通知。自定义拦截器用 `lastValueFrom` 包装请求，取消外层订阅未必停止底层传输。晚到的服务副作用、历史写入及保存还须检查当前上下文。[完整搜索](../../src/app/components/home-view/home-view.component.ts#L91) · [文件命名](../../src/app/components/home-view/home-view.component.html#L7) · [详情生命周期](../../src/app/components/group-view/group-view.component.ts#L31) · [授权拦截器](../../src/app/interceptor/oidc.authorization.interceptor.ts#L18)

同一角色表内，点击后继续编辑筛选仍导出点击时的快照。换查询、群组、角色、账号或离开页面时作废待交付的旧文件并释放内存。仅刷新令牌且账号与业务上下文一致时不应误取消。比较业务标识，不依赖 Angular 每次检查时新建的上下文对象引用。[导出快照和销毁测试](../../src/app/components/common/user-table/user-table-export.spec.ts#L115) · [角色上下文](../../src/app/components/group-view/group-view.component.ts#L54)

**群组身份、角色与所有者（DR-009）。** 当前个人资料按显示名合并隶属、拥有和审核群组。改为用目录认可的稳定标识合并并保留角色并集。现有导航使用群组邮箱，若目录确认其在该范围内唯一，则按其规范比较。缺失邮箱时仅使用双方认可的替代标识，否则保留不同记录，避免凭同名合并。渲染时的行跟踪键遵循同一规则，缺标识的多行不能共用空键。只有可路由的标识才提供详情链接。反复出现的同一群组可合并，名称相同、地址不同的两组均须可见。[资料聚合](../../src/app/components/user-view/user-view.component.ts#L115) · [群组字段](../../src/app/data/mail-group.ts)

本人资料可显示“我的角色”。他人资料中，建议明确标注“该用户的角色”，仅展示由该资料关系可证明的值。搜索页的 `MyRoles` 按 API 定义的主体使用，缺省表示未知。既有角色选项保留，显示与筛选针对同一主体。产品与 API 负责人须确认他人资料的主体及缺失语义，任何显示角色均不授予操作权限。屏幕与工作簿均优先使用有定义的 `OwnersDN` 数组长度（空数组为 0），缺失时用 `Owners` 数组长度，两者都缺失时保留未知。建议未知在界面和文件中留空，若下游以 0 作约定则先签认兼容规则。[角色模型](../../src/app/data/mail-group-full.ts#L13) · [现有筛选](../../src/app/pipes/filter-groups.pipe.ts#L58) · [屏幕数量](../../src/app/components/common/group-table/group-table.component.html#L87) · [文件数量](../../src/app/components/common/group-table/group-table.component.ts#L174)

<a id="exports"></a>
## 5. 三类 Excel 导出契约

| 导出入口 | 现有语义与 v2 决定 |
| --- | --- |
| 普通人员清单 | 按点击时全部匹配行跨页生成，既有匹配人数上限 200。保留列、文件名、文本单元格处理和可用条件，核对下游分类规则。[人员导出](../../src/app/components/common/user-table/user-table.component.ts#L232) |
| 普通群组清单（DR-009、DR-012） | 当前本地同步生成整份输入数组，未按当前页或筛选裁剪，也没有角色报表的 200 人上限。保留此范围作为兼容基线，数据负责人确认行集和标签。P4 单独测最大普通群组报表。若确实超出预算，才评估工作线程、服务端生成或新上限，各方案分别增加内存传递、服务契约或功能限制。[群组导出](../../src/app/components/common/group-table/group-table.component.ts#L166) · [Excel 写入](../../src/app/service/download-excel.service.ts#L17) |
| 群组详情中的五类角色表（DR-002、DR-006、DR-008） | 无筛选时用群组和角色范围的 GET 获取文件。有筛选时，当前客户端快照跨页匹配行、GET 通用标签元数据并本地生成。另一份后端提案采用按群组和角色提交选中标识的 POST。模拟服务支持前一种模式，且测试明确预期 POST 返回 404。本地写入分类属性。加密、使用权限及视觉标记取决于获批的保护要求。[导出服务](../../src/app/service/group-members-export.service.ts) · [后端提案](../../group_filtered_excel_export_backend_design.md#L7) · [模拟测试](../../mock-server/group-members-export.test.js#L38) · [标签属性](../../src/app/data/excel-label.ts#L22) |

**筛选角色报表的发布阻塞条件。** API 与数据负责人须签认一个有版本的契约，写明可导出的群组和角色、谁对调用者授权、群组成员数的权威来源和 200/201 的执行位置、匹配快照或标识约束、拒绝状态、分类或加密要求及允许的接收方。通用元数据没有群组和角色，不能单独证明特定导出被授权。若现部署允许读取者在客户端导出，需证明服务已适当限制源数据，且负责人接受这一授权模型。若要求逐次按组授权或服务端保护，需另行批准支持该要求的接口。既不把设计稿当作已上线 API，也不在两个契约之间自动重试。策略确定前只可用合成数据做验证。[角色导出分支](../../src/app/components/common/user-table/user-table.component.ts#L259)

空结果、拒绝、缺失必需标签、错误响应或上下文失效均停止文件交付。按钮状态与实际资格一致。避免重复点击，错误后可重试。无筛选分支目前只检查 Blob 大小。交付前须验证成功状态、契约约定的文件类型和可辨识的工作簿内容，拒绝 HTML 登录页、JSON 错误体和空内容。扩展名、非零大小或 MIME 单项均不足以证明内容有效。若批准加密工作簿，须采用与该格式兼容的检查。受管 Edge 若无法在异步响应后保存，先验证“文件就绪后由用户点击保存”，只向企业允许的目的地交付，完成、取消、离页即释放。P3 在获准应用打开文件并核对行、内容和适用保护。[保存逻辑](../../src/app/components/common/user-table/user-table.component.ts#L269) · [FileSaver iOS 说明](https://github.com/eligrey/FileSaver.js#ios)

<a id="delivery"></a>
## 6. 发布配置、验收与回滚

**API 与 IIS（DR-006）。** 源码默认及 QA 的 API 基址分别为 HTTP 回环地址 8443 和 7194 端口。iPhone 上二者均指向手机。版本接口决定身份配置，首次访问即依赖正确基址。发布方须在实际交付的优化制品及设备请求中证明存在可达、获批的 HTTPS API。优先沿用同源 API，独立域另外核验 CORS、受众与授权接收范围。在承载 API 的代理或 IIS 中先路由 API，所有 API 路径及错误状态均避开 SPA fallback，同时保留目录深链接刷新。验证版本 JSON 结构、401/403、未知 API 的真实错误和工作簿类型。比较优化 QA 与生产的最终响应头、外部 CSS 和冷缓存首屏。生产已有 `inlineCritical: false` 和 `script-src 'self'`，以此作为回归基线。[环境配置](../../src/environments/environment.qa.ts) · [版本加载](../../src/app/service/config.service.ts#L23) · [IIS 重写](../../src/web.config#L5) · [构建配置](../../angular.json#L64)

<a id="acceptance"></a>
### P1–P4 验收

使用同一批合成 QA 数据。在企业实际部署且在微软支持范围内的最旧和当前 iPhone/iOS/Edge 组合上验收，并记录 Windows 11 Edge 版本、显示缩放及输入方式。模拟窗口可以判断重排，软键盘、VoiceOver、真实登录、企业协议和文件策略须用受管 iPhone 验证。[Edge 支持范围](https://learn.microsoft.com/en-us/deployedge/microsoft-edge-supported-operating-systems)

| 活动 | 复审后必须交付的证据与通过条件 |
| --- | --- |
| **P1 · 身份、详情与数据隔离** | 在干净的受管 Edge 从带参数的详情链接进入，登录后到同一记录。验证刷新、到期、真实退出和 A→B 切换，回调无循环。B 和未认证页均看不到 A 的历史、待保存文件或过期响应。服务端拒绝无权限请求。使用受控请求验证授权头目标，核实版本 JSON、IIS 深链接及实际 CSP。 |
| **P2 · 表格、搜索和触控** | 320 CSS 像素下根元素 `scrollWidth ≤ clientWidth + 1px`，能纵滑页面并横滑到最后一列。检查横竖屏、键盘弹出与收起、末行电话、悬停提示的触控入口、键盘可达和焦点返回。验证单行、16→1、空集、多页、全部现有筛选、跨页城市和新数据刷新。使用不同 Title、Division、MSID 和 Cost Center，以及同名异址、同组多角色、空或缺失 Owners 数据逐列核对。对 `abs'test tester user`、`test/sale@abc.com.cn`、`tester&market@abc.com.cn` 验证输入与粘贴、人员或群组单类建议、混合建议、完整搜索及详情，Teams 在获准客户端显示完整收件人。慢 A、快 B 逆序时只显示和导出 B。头像与大图在两端均成功解码，`naturalWidth` 和 `naturalHeight` 大于 0。另测缺图占位、关闭预览和备注安全格式。 |
| **P3 · 导出与设备策略** | 逐一核对三类报表的文件名、行集和标签。角色表覆盖有无筛选、全部五种角色、空选、跨页、199/200/201、无权与重复点击。慢响应中同一上下文修改筛选保留快照，换组、换账号和离页不交付旧文件。错误状态、伪装成文件的 HTML 和标签失败均不产生文件。对获准与禁止的接收方分别验证预期结果。DR-002 仍开放时不能判该项通过。 |
| **P4 · 性能和 Windows 回归** | 同设备、数据及网络多次比对基线与候选。记录 TTFB、冷启动首屏、筛选至绘制、接口及头像请求数。另在最旧 iPhone 导出数据负责人确定的最大普通群组清单，分别记录点击至文件就绪、就绪至获准应用打开、行数、主线程响应及可得的内存或系统终止证据。先签认规模和容差，再决定是否需优化或改契约。Windows 复测鼠标、Tab、方向键、Enter、缩放和菜单。 |

两端均走首页历史、完整搜索、Profile 与 Groups 标签、照片预览、群组详情各角色表和另页打开的入口。使用同一 QA 夹具核对双方记录的业务值、导出行数及权限。仅对已获授权的功能判定可操作。

<a id="provenance"></a>
### 来源与回滚（DR-013）

基线提交为 `6f53b1e78f92c11f785cce22c30759ccab5742aa`，关键锁文件、导出服务及测试还在未跟踪状态。当前提交号无法单独重建这一快照。本轮独立构建使用的源输入与本地制品指纹见[核验记录](review-resolution-round-1.md#verification)。发布方应分别记录真实在用的基线、待放行 QA 候选和可恢复的最近已验证版本，各自关联不可变源版本或可恢复的输入清单、依赖锁、工具链、有效 API/身份配置版本、IIS 规则和最终响应头、制品摘要及测试证据。配置记录排除凭据。恢复时取同一版本的制品及配套配置，复验登录、样式、搜索、照片与授权导出。真实候选及回滚制品编号仍待发布方提供。

## 待负责人确认及剩余风险

| 负责人 | 未决项与影响 |
| --- | --- |
| API、数据负责人 | DR-002 保持发布阻塞。另确认普通清单导出范围与标签、他人资料角色的主体、群组身份及未知所有者数的下游语义。 |
| 身份、终端管理 | 确认 SSO 与退出责任、账号分区及保留政策、最旧设备、可接收文件的应用和协议处理程序。错误归属可能造成循环登录、跨账号显示或交付失败。 |
| 发布、安全 | 提供可达的 HTTPS QA、实际路由优先级、最终 CSP 和三个环境角色的制品标识。照片兼容方案仍有内存开销，备注格式须经样本验收。 |
| 产品、QA | 批准最大普通群组清单及性能容差，核对 320px、软键盘、VoiceOver、菜单、实际收件人和照片解码。自动化通过不能替代这些设备结果。 |

**本轮验证结果。** 两种优化构建均成功，初始包约 1.80 MB，超过 1.50 MB 告警预算。桌面无界面 Edge 的 135 项 Karma 用例和 1 项模拟导出用例均通过。应用模板及 TypeScript 诊断为 0，单独对 spec 根执行 Angular AOT 检查有 144 条诊断。部署身份、授权导出、受管 iPhone 真机与代表性大数据集仍待验收。当前交付状态为待独立复审。[完整核验记录及制品指纹](review-resolution-round-1.md#verification)
