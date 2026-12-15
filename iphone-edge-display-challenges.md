# iPhone Edge 显示与交互技术难点清单

2026 年 12 月 15 日 · 目录应用 · [原始需求](proposal.md) · [技术设计](final-approved-design.md) · [验证计划](final-validation-plan.md)

**建议先从首页搜索，在软键盘弹出时点选“View all People”，进入完整结果后横滑到末列，再打开并关闭联系菜单。** 这条路径同时覆盖固定宽度、可见高度、表格滚动、焦点和弹层定位。人员和群组详情也复用其中的组件，先解决共享问题可以减少重复修改。

本文供开发拆分与测试排查使用，覆盖全站公共界面、User Profile、User Group、群组详情及 Excel 导出。仅排查公共页面时，先看第 1、2 节，再看第 4 节的公共状态。本文不改变原审批范围、API、权限或发布条件。

| 阅读说明 | 含义 |
| --- | --- |
| 证据 | “依据”列为当前工作树的静态观察或所链接的设计要求。可能的遮挡、误触、延迟、内存压力及设备策略影响均待验证。**本清单没有新增真机实测结果。** |
| 难度 | 高表示需要协调多个组件、异步状态或外部环境。中表示局部交互与布局联动。低表示通常可复用已有处理。属于相对工程判断，不能据此认定缺陷已发生或估算工时。 |
| 适配边界 | 沿用现有 Angular 21.2.25、TypeScript 5.9.3、AppModule、路由、组件和样式体系。桌面保留现有行为。按实际可用空间调整布局，不按浏览器名称分叉。 |
| 验证编号 | Q0–Q12 引用配套验证计划。H0–H7 及发布阻塞项沿用[设计决策表](final-approved-design.md#decisions)。本清单中的编号仅定位问题。 |

## 1. 全站布局、触摸与可访问性

| 编号 · 难度 | 依据及可能影响 | 处理建议与通过条件 |
| --- | --- | --- |
| UI01 · 高 | [全局样式](../../src/styles.css#L26)在 `html` 上设置双向滚动，`body` 和主内容区裁切溢出。宽内容可能推动整页或被截断。 | 从溢出元素逐层检查实际宽度和滚动容器。让 Flex 子项可收缩，保持页面纵向滚动。横滑一张表时，页头、其他表、分页和按钮横向位移均为零。禁止用全局裁切掩盖超宽。 |
| UI02 · 中 | [设备宽度视口](../../src/index.html#L8)已有配置。地址栏展开、键盘、横屏、小屏和缩放下的实际可用区域仍需测量。 | 以可用宽高限制提示、对话框和固定控件。实测屏幕边缘、底部操作及焦点无遮挡。旋转、缩放及收起键盘后保留当前记录、筛选、页码和选中项，无额外业务请求。 |
| UI03 · 中 | [导航模板](../../src/app/components/common/navigation-bar/navigation-bar.component.html#L9)用 25% / 50% / 25% 分区，包含 150px 标志、搜索、内网、头像、姓名及帮助。长姓名会挤占空间。 | 空间不足时允许分行，搜索独占一行。最窄宽度下所有链接可见且可点，输入框不被遮挡。桌面保持原有分区及跳转方式。 |
| UI04 · 中 | [人员表](../../src/app/components/common/user-table/user-table.component.html#L136)有可点击单元格和图标链接。[群组表](../../src/app/components/common/group-table/group-table.component.html#L125)含链接内按钮。滑动、点图标和点行的意图容易混淆。 | 导航用链接，操作用有名称的按钮。斜向滑动不误入详情，一次点击只触发预期操作。触控目标按 [C02](final-approved-design.md#c02) 核对 24×24 CSS 像素或已记录的例外。保留鼠标、缩放及常规链接操作。 |
| UI05 · 高 | [Contact 菜单](../../src/app/components/common/user-table/user-table.component.html#L188)在表格内，新增局部滚动边界后可能裁切菜单，尤其是单行、末行及最右列。 | 先验证原菜单。若复现裁切，优先复用已有 ng-bootstrap 将该弹层挂到 body，仍无法稳定定位再局部行内展开。每个入口只用一个控制器。滚动或旋转后菜单跟随或安全关闭，焦点回到原按钮。 |
| UI06 · 中 | [通知样式](../../src/app/components/common/notification/notification.component.scss#L32)固定 300×55px 且裁切内容，[Dismiss 依赖悬停显示](../../src/app/components/common/notification/notification.component.scss#L142)。多行错误可能读不全。 | 按内容换行并限制最大宽度。保留现有鼠标行为，提供始终可达的关闭方式。单条、多条和全部关闭分别验证。成功、失败和拒绝有明确文本，放大字体后仍能读完及关闭。 |
| UI07 · 中 | [信息框](../../src/app/components/common/info-modal/info-modal.component.html#L1)、[群组提示框](../../src/app/components/group-view/group-view.component.html#L265)及照片预览存在不同实现。浮层与底层页面可能争用焦点。 | 仅对实际可达的入口测试。打开时读出标题，模态期间焦点留在框内，长内容能滚至末尾。触摸关闭及外接键盘 Escape 均有效，关闭后焦点和页面滚动恢复。非模态提示不锁住焦点。 |

## 2. 快速搜索、完整结果与最近访问

[路由表](../../src/app/app-routing.module.ts#L13)将首页、`/search` 和 `/search/:filter` 交给 `HomeViewComponent`。[导航建议](../../src/app/components/common/navigation-bar/navigation-bar.component.html#L39)使用独立模板并复用人员表。不要只修改名称相近的 `SearchResultViewComponent`，也不要把完整搜索的控件带入建议和历史。

| 编号 · 难度 | 依据及可能影响 | 处理建议与通过条件 |
| --- | --- | --- |
| SR01 · 高 | [快速搜索](../../src/app/components/common/navigation-bar/navigation-bar.component.html#L24)配置 3 个字符、500ms 延迟，建议容器固定 800px，群组按两列排列。软键盘可能挡住下半区。 | 保留桌面 800px 及原触发规则。窄屏限制面板边界、长项换行、必要时内部纵滚。每类最多十条，People、Groups 及各自的 View all 均可选。键盘打开时能点到最后一项，无需先收起键盘。 |
| SR02 · 高 | [按键处理](../../src/app/components/common/navigation-bar/navigation-bar.component.ts#L120)维护人员索引，模板另有 typeahead、群组及两个完整结果入口。失焦、输入法确认及回车可能与选择冲突。 | 用实际可选项核对高亮和焦点顺序。覆盖仅群组、少于十人、混合、空结果。中文确认不提前跳转，点选或 Enter 仅跳转一次，无选中时进入完整搜索。Escape 关闭，Tab 可退出，VoiceOver 能读出活动项。 |
| SR03 · 高 | [首页查询](../../src/app/components/home-view/home-view.component.ts#L46)区分结果类别和历史，[搜索服务](../../src/app/service/search.service.ts#L12)负责请求。弱网、快速切换及特殊字符可能让列表与当前查询不对应。 | 测试 A→B→A 逆序返回、返回上页、清空、单字符与断网。只展示最新请求所属类别、数据及计数，区分加载、失败与空集。按第 6 节样本核对建议、完整结果和详情为同一记录，代理与回跳也要验证。 |
| SR04 · 高 | [人员表](../../src/app/components/common/user-table/user-table.component.html#L35)和[群组表](../../src/app/components/common/group-table/group-table.component.html#L36)将滚动写在 table 上。人员 Name 最小 150px，Contact 最小 280px，单这两列已超过 390px。 | 每张表用受限宽度的外层横滑。表头、筛选和表体一同移动。标题、计数、表级菜单和分页留在外面。保留各入口应有的全部列。末列可读可点，Tab 可进入有名称的区域、横移并双向退出。 |
| SR05 · 高 | [人员筛选](../../src/app/components/common/user-table/user-table.component.html#L43)和[群组筛选](../../src/app/components/common/group-table/group-table.component.html#L43)混用文本 keydown 和选择事件。软键盘、粘贴、清除及中文组合输入需要核对提交时机。 | 以实际提交的模型值驱动更新，避免一次编辑重复计算。逐项设值和清除，再组合两项。输入框始终可见。从全部分页数据提取 City、Building 选项。有效筛选变化回第 1 页，单纯旋转、横滑和收键盘不重置。 |
| SR06 · 中 | [人员分页](../../src/app/components/common/user-table/user-table.component.html#L236)与[群组分页](../../src/app/components/common/group-table/group-table.component.html#L152)按过滤结果计算。同页可出现多个实例。 | 每页 15 行。验证第 16 条、末页缩至 1 条、零条再加载。筛选后的有序记录、总数与分页一致。不同实例的控件 ID、当前页、焦点和筛选独立，分页按钮在窄屏不挤出屏幕。 |
| SR07 · 中 | [人员 MSID 单元格](../../src/app/components/common/user-table/user-table.component.html#L177)的标记异常，[现有验证记录](final-validation-plan.md#evidence)报告模板解析为字面文本。仅看布局截图可能漏掉错误字段。 | 作为跨平台显示正确性问题处理。用不同值及空值逐格对照姓名、职称、部门、城市、楼层、MSID 和成本中心。确认实际值、列、匹配高亮一致，无模板片段。 |
| SR08 · 中 | [首页](../../src/app/components/home-view/home-view.component.html#L3)复用同一批表格展示历史和搜索。[历史服务](../../src/app/service/local-storage.service.ts#L17)使用本地存储。 | 历史保留自身列和空态，不显示搜索专属筛选或下载。按 H3、Q5 验证两类各最多十条、去重、清除、存储失败和切换账号。可选历史不可用时仍可打开授权详情，不显示他人记录。 |
| SR09 · 低 | [高级搜索](../../src/app/components/advanced-search-view/advanced-search-view.component.html#L1)存在多标签及占位内容。仅凭路由无法认定生产中的可用工作流。 | H1 核对已发布入口。对确认在用的标签测试换行、焦点、选中态和内容可达性。记录未启用入口，不借适配新增高级搜索功能。 |

## 3. User Profile、User Group 与群组详情

本节区分**用户资料内的群组列表**与**进入某个群组后的详情页**。表格滚动和筛选沿用 SR04–SR06。字段、身份和角色问题两端均可能受影响，不能归因于 iOS。

| 编号 · 难度 | 依据及可能影响 | 处理建议与通过条件 |
| --- | --- | --- |
| PG01 · 中 | [用户详情头部](../../src/app/components/user-view/user-view.component.html#L3)同时展示照片、本人编辑入口及身份信息。GlobalUserAccount 与其他账号的详情分支不同。 | 允许长姓名、地区和标签分行。分别验证本人、他人、全局账号和缺失字段。本人专属入口不得错误显示。状态说明无需依赖颜色或鼠标 title。 |
| PG02 · 中 | [Profile / Groups 标签](../../src/app/components/user-view/user-view.component.html#L52)与 Create group 同区。Groups 的 `aria-controls="MyGroups"` 与面板 `id="groups"` 不一致。 | 标签与操作可重排，保持视觉顺序、面板 ID、选中状态和读屏关联一致。触摸及键盘切换后，显示正确的 Profile、My Groups 或 Groups。切回后焦点清晰可见。 |
| PG03 · 中 | [Profile 分栏](../../src/app/components/profile-view/profile-view.component.html#L7)已有响应式栅格，[联系信息](../../src/app/components/profile-view/profile-view.component.html#L147)内仍有 3/9 分栏及长邮箱、两处地址、多号码等。 | 保留已有响应式布局，仅让放不下的字段转为上下排列。检查超长无空格邮箱、长职称、主次办公地点和空字段。视觉换行不能改变实际复制值或链接。 |
| PG04 · 中 | [组织关系](../../src/app/components/profile-view/profile-view.component.html#L10)多次复用[人员条目](../../src/app/components/common/org-user-item/org-user-item.component.html#L2)。长列表、头像和相似姓名使层级及目标难辨。 | 标题紧邻对应列表，姓名和职称可读，点击范围不重叠。验证上下级、助理、多人和空列表。点击相似姓名后按唯一标识核对详情，返回后可继续浏览。 |
| PG05 · 中 | [头像](../../src/app/components/common/user-avatar/user-avatar.component.html#L2)含占位与图片状态，[大图](../../src/app/components/user-view/user-view.component.html#L100)为自定义对话框。慢响应、旋转或换人后可能出现旧图或关闭按钮不可达。 | 验证有图、缺图、拒绝、图片解码失败、快速换人及横屏预览。图片比例正确，关闭可达且符合 UI07。绝不显示上一人的图片，失败保留占位。缓存压力见 EN05。 |
| PG06 · 高 | [用户群组合并](../../src/app/components/user-view/user-view.component.ts#L116)对 OwnerOf、ModeratorOf 按名称查重。同名不同组可能被合并。[用户群组列表](../../src/app/components/user-view/user-view.component.html#L77)要求另页打开。 | 按 H4 核实稳定标识、角色主体和别名。用同名不同组、同组多角色和空键核对行数与目的地。无法确认时不猜测合并。保留新标签页行为，原列表筛选和页码不丢失。 |
| PG07 · 高 | [群组行](../../src/app/components/common/group-table/group-table.component.html#L116)涉及 MyRole / MyRoles、MembershipAdmin 不同拼写、Owners 数量、Restricted 和 ACL。可见按钮与实际权限可能不一致。 | H4 核对本人、他人和搜索场景。对照角色、管理方式、ACL、限制、人数为零与未知。查看者权限决定操作，不能按被查看者角色推断。核实实际发布链接，不能以占位目标通过验收。 |
| PG08 · 中 | [群组详情](../../src/app/components/group-view/group-view.component.html#L87)使用多个 `col-3`，[更多设置](../../src/app/components/group-view/group-view.component.html#L185)会增加字段。长地址、分类、策略说明和按钮易挤压。 | 按空间从四列重排为两列或一列。测试有无备注、长地址、See more / less、静态组和全局组。展开后没有覆盖，收起后焦点可见。加入、退出、联系及禁用原因均可按既有权限理解和操作。 |
| PG09 · 高 | [群组备注](../../src/app/components/group-view/group-view.component.html#L90)经 [safeHtml 管道](../../src/app/pipes/safe-html.pipe.ts#L12)直接信任 HTML。长内容可能撑宽页面，同时涉及内容安全。 | 按 [C07](final-approved-design.md#c07) 使用 Angular 的 HTML 净化。验证允许的链接、换行和格式，危险内容不得执行。纯文本方案须经产品确认，不能靠隐藏备注或放宽安全控制解决布局。 |
| PG10 · 高 | [群组角色区](../../src/app/components/group-view/group-view.component.html#L189)最多同时出现五个表实例，另有 Members 缺失说明。 | 核对 Owners、Moderators、Permitted Senders、Members、Admins 的数据和标题。仅 **Members 与 Permitted Senders** 显示筛选。逐表横滑、切页、开菜单，其他表保持原状。验证 199、200、201 人时说明与操作，详见 EX03。 |

## 4. 联系操作、访问状态与性能

以下是“界面已经出现但业务未必能完成”的风险。需要实际接收应用、受管策略或服务证据的项目单独验收，避免把外部拒绝误判为 CSS 故障。

| 编号 · 难度 | 依据及可能影响 | 处理建议与通过条件 |
| --- | --- | --- |
| EN01 · 高 | [人员表联系入口](../../src/app/components/common/user-table/user-table.component.html#L188)和[个人资料](../../src/app/components/profile-view/profile-view.component.html#L198)包含邮件、Teams、企业电话和 No Texting。号码可能有多个，提示含鼠标事件。 | 让每个号码可独立点选，提示可触摸打开并关闭。用别名和多号码验证目标收件人、Teams 账号和号码。保留获准的 `ciscotel`，不可私自切换到个人拨号应用。处理程序缺失或被拒时不报告成功。 |
| EN02 · 中 | [复制回调](../../src/app/components/profile-view/profile-view.component.ts#L75)无论成功与否均使用 `alert-success`。复制结果和目标应用能否粘贴是两个判定。 | 分别核对成功、失败提示和实际粘贴值，包括换行与特殊字符。验证允许与拒绝的应用。失败时保留获准信息的阅读能力，禁止绕过管控。 |
| EN03 · 中 | [内网和帮助](../../src/app/components/common/navigation-bar/navigation-bar.component.html#L86)、编辑照片、创建群组及[群组详情链接](../../src/app/components/common/group-table/group-table.component.html#L102)可能切换标签页或应用。 | 从用户手势触发，检查 H1 确认的入口、目标页面、受管网络、单点登录和返回路径。外部跳转被拒时，原页面仍可继续操作。不要把浏览器已尝试打开当成接收方已成功处理。 |
| EN04 · 高 | [应用外壳](../../src/app/app.component.html#L1)按认证状态展示导航，另有[回调等待](../../src/app/components/auth/auth.component.html#L1)、[到期登录](../../src/app/components/logout/logout.component.html#L1)、[未授权](../../src/app/components/unauthorized/unauthorized.component.html#L1)与[禁止访问](../../src/app/components/forbidden/forbidden.component.html#L1)页面。 | **H2 沿用 Windows 11 登录及认证状态保存方式，不增加 iOS 认证改造。** 在受管设备测试深链、既有 MFA、回跳、锁屏、后台恢复、双标签页及换账号。等待态能结束，允许时回正确记录，拒绝时不泄露旧内容。区分 401、403、网络失败及空结果，避免登录循环。 |
| EN05 · 高 | [照片服务](../../src/app/service/user-photo.service.ts#L8)设 400 项缓存和最多 4 个并发请求。长列表、快速翻页、反复预览和生成大文件可能增加等待及内存压力。 | 保留现有缓存和队列。按 Q6 做 20 轮浏览与释放，核对请求合并、预览释放及账号隔离。按 Q11 分测冷启动、筛选至绘制、图片和最大文件，记录意外重载。H7 未签认数值前不判断性能达标，不预设需要升级或重构。 |

## 5. Excel 导出按钮、状态与文件显示

应用负责入口、权限状态、进度、错误和安全交付。工作簿在获准接收应用中打开核对。**不新增网页 Excel 预览器**，也不把工作表为了适配手机而删列。

| 编号 · 难度 | 依据及可能影响 | 处理建议与通过条件 |
| --- | --- | --- |
| EX01 · 中 | [人员表图标和菜单](../../src/app/components/common/user-table/user-table.component.html#L19)与[群组表入口](../../src/app/components/common/group-table/group-table.component.html#L18)位于窄屏标题区。图标、长标题、计数及进行中状态易互相遮挡。 | 表级操作可分行，始终在横滑区外。两入口资格、名称、禁用原因和忙碌提示一致。连续点按只执行一次。成功、失败、取消和过期均有可读反馈，状态恢复后可按权限重试。 |
| EX02 · 高 | [普通人员导出](../../src/app/components/common/user-table/user-table.component.ts#L256)与[普通群组导出](../../src/app/components/common/group-table/group-table.component.ts#L162)的目标范围不同。可见页容易被误解为导出范围。 | 按 [C10](final-approved-design.md#c10) 核对普通人员取跨页全部匹配行，1–200 行才允许生成。普通群组取完整输入，包含被筛除的行。分别比对工作簿的列名、行数、顺序、字段和空值。 |
| EX03 · 高 | [角色表绑定](../../src/app/components/group-view/group-view.component.html#L191)、[事件路径](../../src/app/components/common/user-table/user-table.component.ts#L219)及 EX01 的普通写入入口存在差异。手机上的可见按钮不足以证明角色授权正确。 | H5 签认契约后测试五种完整角色报表，仅 Members、Permitted Senders 支持筛选报表。总人数 200 且 Members 缺失或空时展示说明，无该角色操作，其他角色独立判断。超过 200 人所有角色均拒绝，即使只匹配一人。人数未知不按零处理。 |
| EX04 · 高 | [角色报表行集要求](final-approved-design.md#c10)涉及点击后继续筛选、切组、切账号、延迟响应和后台恢复。 | 对照点击时的有序记录及角色。原上下文内改变筛选不改变已点击快照。离开或切换上下文取消待交付文件。行集不符、授权失败或文件无效时交付零份，提示刷新或重新操作。 |
| EX05 · 高 | [保存调用](../../src/app/service/download-excel.service.ts#L65)使用 FileSaver。延迟返回后能否保存、分享、打开及保留保护标签，需受管设备验证。 | 实测即时与延迟交付、策略允许和拒绝、取消及应用切回。若确证需要再次手势，按 C10/H6 提供有时限的保存入口。核对文件名、真实 Excel 内容、分类与使用权限。拒绝时零交付，禁止转发至未获准应用。 |

**发布限制。** DR-002 仍须 H5 签认、[Q2 实际授权](final-validation-plan.md#q2)和 [Q8 文件交付](final-validation-plan.md#q8)同时满足。页面渲染、模拟服务和下载提示均不能单独关闭此项。

## 6. 验证顺序与最小复测集

### 先确定能用来对照的版本

[Q0 参考基线](final-validation-plan.md#q0)要求明确版本、构建及测试结果、Windows 参考行为和设备清单。[12 月 14 日记录](final-validation-plan.md#evidence)中两种构建失败，完整测试在编译阶段停止。该记录只适用于当日输入。本次为静态整理，未重新构建，不能据此判断之后的版本。Q0 未通过前可准备样本和现有获准环境的验证，不能把该快照当作通过的回归基线。

Q0 通过并按[既有变更流程](final-approved-design.md#start)确认范围后，先处理 UI01、SR04 的滚动边界，再处理导航与键盘、菜单和焦点，最后逐页复验详情及表级操作。独立界面工作无需等待无关的导出契约。身份、历史、照片、字段、外部接收应用和导出各自按对应的 H/Q 条件推进。

### 测试人员可直接执行的场景

| 场景 | 设置、操作与判定 | 对应验证 |
| --- | --- | --- |
| 全页宽度 | Windows 11 Edge 参考宽度及缩放、320 / 375 / 390 CSS 像素模拟宽度、受管 iPhone Edge 实际横竖屏。逐页记录根元素 `scrollWidth ≤ clientWidth + 1px`。表格滑到两端，非表格区域横向位移为 0。长内容及打开键盘、菜单、弹层后重复。 | [Q10](final-validation-plan.md#q10) |
| 搜索到详情 | 用合成数据分别输入和粘贴 `abs'test tester user`、`test/sale@abc.com.cn`、`tester&market@abc.com.cn`。从建议及对应 View all 进入详情。记录目标 ID、类别及请求次数，核对有无错误跳转或重复提交。 | [Q1](final-validation-plan.md#q1)、[Q4](final-validation-plan.md#q4)、Q10 |
| 多列筛选 | 准备至少 16 行，第 2 页独有的 City、Building 及两组已知交集。人员覆盖姓名、Title、Division、City、Building、MSID、Cost Center。群组覆盖名称、描述、角色、Managed、Restricted。逐项从第 2 页测试，组合、旋转、逐个清除，比较有序 ID 和总数。 | [Q7](final-validation-plan.md#q7)、Q10 |
| 资料、角色与触控 | 本人、他人、全局用户、同名异组、五种角色、长备注、单行与末行。触摸、VoiceOver、外接键盘分别完成横移、选中、弹层关闭和焦点返回。桌面复验悬停、鼠标、Tab、Shift+Tab、回车和原有新标签页。 | [Q5](final-validation-plan.md#q5)、Q7、[Q9](final-validation-plan.md#q9)、Q10 |
| 受管环境 | 按 H1 核准的最旧及当前组合覆盖窄屏和低内存机型。记录具体 iOS、Edge 构建、地区、引擎证据、策略及网络。测试断网恢复、深链登录、前后台、两账号、照片、外部应用、复制和文件实际打开。桌面模拟只作布局预检。 | Q1、Q2、[Q3](final-validation-plan.md#q3)、Q4–Q5、[Q6](final-validation-plan.md#q6)、Q8–Q9、[Q11](final-validation-plan.md#q11) |
| 导出边界及发布 | 分别准备 0、1、199、200、201 行的人员结果和 199、200、201 人群组，区分匹配数与权威总人数。比对普通群组全量、角色完整及筛选报表。复核允许与拒绝路径，发布时另验制品恢复。 | Q2、Q7–Q8、Q11、[Q12](final-validation-plan.md#q12) |

**记录模板**　每个编号及设备组合单独记录。仅保留合成数据、脱敏截图或录像、技术测量及证据位置。不得写入令牌、Cookie 内容、真实人员资料或受保护的报表内容。

| 编号 / Q 项 | UI、API、配置版本及环境 | 设备、方向、输入及网络 | 操作与预期 | 实际值及证据 | 结论 / 负责人 / 复测版本 |
| --- | --- | --- | --- | --- | --- |
| 待填 | 待填 | 待填 | 待填 | 待测 | 待验证 |

任一必需操作不可达、记录错误、非预期重复触发、跨账号显示、未授权交付或桌面功能回归均判失败。缺设备、环境、批准或可核验证据的项目保留为待验证。最终支持范围及发布决定以[放行表](final-validation-plan.md#release)为准。
