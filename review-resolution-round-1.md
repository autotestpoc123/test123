# 第一轮设计评审处置矩阵

2026-12-09 · 方案架构负责人答复 · 待独立复审。共 13 项，10 项 Accepted，2 项 Partially Accepted，1 项 Requires Clarification。处置表示 v2 对意见的设计决定，修复、真机验收和发布状态另行验证。[被评审的 v1](validated-design.md) · [独立评审原文](design-review-round-1.md) · [修订设计 v2](validated-design-v2.md)

| 意见 | 原严重度 | 处置 | 对方案的影响及 v2 落点 |
| --- | --- | --- | --- |
| DR-001 | Blocker | Partially Accepted | 缺少经验证的登录发起方。核正路由数量，身份团队须确认由网关或 SPA 负责。[登录责任](validated-design-v2.md#session) |
| DR-002 | Blocker | Requires Clarification | 两种筛选导出契约确实冲突。用户确认尚待负责人决定，保留发布阻塞。[角色报表](validated-design-v2.md#exports) |
| DR-003 | High | Accepted | 历史读写与有效身份绑定，处理旧键、切换账号和过期响应。[历史边界](validated-design-v2.md#session) |
| DR-004 | High | Accepted | 两个 HTTP 拦截器的授权接收范围需一致，精确豁免版本读取。[令牌目标](validated-design-v2.md#session) |
| DR-005 | High | Accepted | 群组备注采用安全 HTML 绑定，按业务样例验收格式。[备注](validated-design-v2.md#rendering) |
| DR-006 | High | Accepted | 两种构建都包含回环 API。补充交付制品、IIS API 顺序及工作簿验证。[发布配置](validated-design-v2.md#delivery) · [文件交付](validated-design-v2.md#exports) |
| DR-007 | High | Accepted | 桌面复现图片策略与对象 URL 不兼容，增加实际解码及内存验收。[照片](validated-design-v2.md#rendering) |
| DR-008 | High | Accepted | 复现旧搜索覆盖新结果，限定订阅、结果和待保存文件的业务上下文。[请求归属](validated-design-v2.md#results) |
| DR-009 | Medium | Partially Accepted | 同名群组合并及所有者计数偏差已复现。角色主体和缺值语义须由业务确认。[身份及列值](validated-design-v2.md#results) |
| DR-010 | Medium | Accepted | 复现数据收缩后空页，定义重置、校正页码和窄屏页码数量。[分页](validated-design-v2.md#layout) |
| DR-011 | Medium | Accepted | 命名交互元素、统一建议选项、完整编码 Teams 收件人。[操作入口](validated-design-v2.md#layout) |
| DR-012 | Medium | Accepted | 单独测普通群组最大工作簿的生成及实际交付。[P4](validated-design-v2.md#acceptance) |
| DR-013 | Low | Accepted | 建立可校验的输入和产物指纹，明确发布方须补齐的真实基线、候选及回滚标识。[来源与回滚](validated-design-v2.md#provenance) |

## 逐项核验、设计修改及新增风险

### DR-001 · 首次登录和深链接

用 Git 中的基线与工作树逐条比对，包括首页和高级搜索在内共有 **8 条**路由由自动登录守卫改为恒真，原意见写作 7 条。当前 `checkAuth()` 处理已有会话或回调，Login 按钮跳到根路径，受保护路由内未找到显式发起登录的调用。代码不足以判断外部网关是否补上这一步。已有会话的结果不能证明新设备可以进入指定记录。[路由](../../src/app/app-routing.module.ts#L13) · [启动](../../src/app/app.component.ts#L20) · [Login](../../src/app/components/logout/logout.component.ts#L12) · [OIDC 登录行为](https://www.angular-auth-oidc-client.com/docs/documentation/login-logout)

接受首次访问、真实退出、原深链接返回和服务端拒绝的阻塞条件。保留已存在的网关方案作为可行分支，未授权直接恢复全部守卫。新增风险是双重登录发起、回调自循环或返回外站。身份与发布负责人需用干净配置文件记录一次有效的站内回跳，并覆盖 401 与 403。

### DR-002 · 筛选角色报表的契约

客户端有筛选时 GET 通用标签元数据，在点击时选定的数据上调用本地 Excel 写入器。无筛选时 GET 带群组和角色的文件。后端提案以组和角色为范围 POST 选中标识，模拟测试则要求 POST 返回 404，复跑通过。客户端的人数判断依赖返回的群组数据，标签写入的是工作簿自定义属性。通用元数据无法证明一次具体导出的组级授权、权威人数裁决或文件加密。生产服务与企业策略无法从模拟服务推断。[前端分支](../../src/app/components/common/user-table/user-table.component.ts#L259) · [服务契约](../../src/app/service/group-members-export.service.ts) · [后端提案](../../group_filtered_excel_export_backend_design.md#L7) · [模拟契约](../../mock-server/group-members-export.test.js#L38) · [标签写入](../../src/app/data/excel-label.ts#L22)

用户答复为“尚待负责人确认，保留为发布阻塞项”。v2 要求 API 与数据负责人签认契约版本、五类角色、权威成员数及 200/201 边界、服务端授权及所需保护，并在获准应用中打开文件。设计保留两条候选路径，不选定或自动切换。选错会导致越范围导出、漏保护或破坏现有客户端。普通群组清单另有既有行集契约和性能验收。

### DR-003 · 最近查看跨账号

写入方按全局键保存普通账号对象和完整群组对象。首页直接读取，路由出口在导航栏的认证条件之外。即使 API 能正确拒绝请求，本地数据仍有独立的展示路径。是否已发生真实账户间暴露尚无部署证据。[人员写入](../../src/app/service/user.service.ts#L31) · [群组写入](../../src/app/service/group.service.ts#L22) · [存储](../../src/app/service/local-storage.service.ts#L47) · [首页读取](../../src/app/components/home-view/home-view.component.ts#L116) · [应用外壳](../../src/app/app.component.html)

v2 在读写前要求确认身份、账号分区、最小显示字段和旧键定向清理，并涵盖失效、两账号、多标签页及晚到响应。旧记录的所有者不可证明，清理会使首次升级后的历史为空。缩减字段也可能使历史列表缺列，须以本来可见的列、顺序、去重、10 条上限和详情导航回归。终端与数据负责人决定同一账号的保留期限。

### DR-004 · Bearer 的发送目标

自定义拦截器以整串 URL 的子串决定是否添加授权头，缺少 origin 与路径段边界比较，版本例外也过宽。即使主 API 部署在同源，这段判断仍然存在。另有 OIDC 库拦截器同时注册。源码证明错误发送的可能性，不能据此认定真实令牌已外发。[自定义拦截器](../../src/app/interceptor/oidc.authorization.interceptor.ts#L18) · [应用注册](../../src/app/app.module.ts#L85) · [版本端点](../../src/app/data/constants.ts#L8)

v2 把令牌范围限定为配置中已批准的 origin 和 API 路径，精确区分公共版本读取。新风险是错误规范化路径或漏配合法独立 API 源而引发 401。用相对与绝对 URL、不同端口、同源非 API、无关来源及版本端点检查两个拦截器的最终行为，测试只使用模拟凭据。

### DR-005 · 群组备注

有效的详情模板把 API 备注通过 `safeHtml` 绑定到 `innerHTML`，该管道直接调用 Angular 的信任绕过 API。当前仓库没有可据以证明所有上游备注已按约定净化的契约。既有 CSP 不能替代这里的数据处理。[群组详情](../../src/app/components/group-view/group-view.component.html#L87) · [信任管道](../../src/app/pipes/safe-html.pipe.ts#L11) · [Angular HTML 安全上下文](https://angular.dev/best-practices/security)

v2 优先采用 Angular 自带的净化绑定以保留有效富文本，纯文本需求可选插值。对已有业务格式和链接做正反验证。新风险是历史备注的格式或链接发生变化，由内容负责人用代表性样本核对本处渲染效果。

### DR-006 · 回环 API、IIS 与文件响应

本轮重新构建并检查优化后的主包。默认 API 是 `http://localhost:8443`，优化 QA 是 `http://localhost:7194`。两个制品都带有将未匹配实体文件、目录的请求重写到首页的规则。当前无筛选导出只检验 Blob 大小。前置代理可以先接管 API，代码不能证明实际生产拓扑已经返回首页。[默认配置](../../src/environments/environment.ts#L3) · [QA 配置](../../src/environments/environment.qa.ts#L3) · [IIS 规则](../../src/web.config#L5) · [文件接收分支](../../src/app/components/common/user-table/user-table.component.ts#L272)

v2 把可达 HTTPS 地址、版本 JSON、真实 API 状态及合法工作簿作为交付验收。须在实际承载层区分 API 和 SPA 深链接，保存前拒绝错误内容。过宽的 API 排除规则可能破坏页面刷新，过窄的文件校验可能误拒获批的加密格式。发布与 API 团队按签认的响应类型同时验证两条路径。

### DR-007 · CSP 与照片解码

图片服务校验 JPEG 后创建对象 URL，行头像和大图均绑定该 URL。打包的图片策略未显式列出 `blob:`。本轮用优化 QA 制品的原始策略、同一张合成 JPEG、临时桌面 Edge 158 配置作受控对照。对象 URL 加载失败，data URL 解码尺寸为 **2 × 3**。这证实该组合下的显示问题，未覆盖受管 iPhone 或现场响应头。[图片服务](../../src/app/service/user-photo.service.ts#L162) · [头像](../../src/app/components/common/user-avatar/user-avatar.component.html#L5) · [大图](../../src/app/components/user-view/user-view.component.html#L107) · [图片策略](../../src/web.config#L41)

v2 首选用现有策略允许的 JPEG 表示方式做真机原型，维持原授权取图、缓存与去重。风险是 Base64 字符串占用更多内存和转码时间。分别验收列表和全尺寸的自然尺寸、占位、关闭清理和滚动期间的请求数。策略调整留给安全负责人，脚本权限不随此项扩大。

### DR-008 · 过期响应和待保存文件

本轮使用当前组件方法依次发起 A 和 B 两次搜索。B 先返回，A 后返回，最终查询名为 B，人员记录来自 A。文件名使用当前查询。群组详情订阅虽带 `takeUntil`，类中没有销毁钩子通知该 Subject。角色导出已有快照、重复点击及销毁测试，它们没有证明同一组件被复用到其他群组时仍然有效。[搜索](../../src/app/components/home-view/home-view.component.ts#L91) · [文件命名](../../src/app/components/home-view/home-view.component.html#L7) · [群组生命周期](../../src/app/components/group-view/group-view.component.ts#L31) · [快照用例](../../src/app/components/common/user-table/user-table-export.spec.ts#L115)

v2 要求只有当前上下文可显示、写历史或保存文件，处理请求逆序、换组、换账号及销毁。保留同一上下文中点击后编辑筛选的快照语义。过度取消会中断合法导出，只取消 RxJS 外层又可能留下底层传输或服务副作用。以原始文件名、记录标识及实际保存次数验证结果。[请求包装](../../src/app/interceptor/oidc.authorization.interceptor.ts#L18)

### DR-009 · 群组身份、角色主体和 Owners

资料聚合按群组显示名查重。本轮传入两个同名、邮箱不同的群组，实际只剩一行。`MyRoles` 是可选字段。三个现有模拟群组按模板规则取 Owners 均为 1，工作簿映射均为 0。群组邮箱和 DN 在模型中也可缺失，缺少“哪个标识永远稳定”以及他人资料的角色属于谁的权威保证。[聚合](../../src/app/components/user-view/user-view.component.ts#L115) · [身份模型](../../src/app/data/mail-group.ts) · [角色模型](../../src/app/data/mail-group-full.ts#L13) · [表格计数](../../src/app/components/common/group-table/group-table.component.html#L87) · [文件计数](../../src/app/components/common/group-table/group-table.component.ts#L174) · [模拟夹具](../../mock-server/fixtures/groups.json)

接受按稳定身份合并、同一语义筛选和统一数量规则。v2 推荐他人资料明示“该用户的角色”，目录方确认身份键，数据方签认角色主体及未知数值的文件表示。缺标识时保留记录，缺角色时显示未知。新风险包括邮箱别名误合并、角色归到错误主体以及空值影响既有 Excel 消费者。覆盖同名异址、同组多角色、无地址、空数组和两类数量来源。

### DR-010 · 缩小数据集后的页码

人员和群组的输入 setter 都未校正页码。本轮将群组第 2 页的 16 行替换为 1 行，实际总数为 1、页码为 2、可见行数为 0。此时分页器条件也为假。人员分页显式设置 `maxSize=3`，群组未设置，项目中未发现覆盖这一差异的全局配置。[群组输入](../../src/app/components/common/group-table/group-table.component.ts#L99) · [群组分页](../../src/app/components/common/group-table/group-table.component.html#L123) · [人员输入](../../src/app/components/common/user-table/user-table.component.ts#L125) · [人员分页](../../src/app/components/common/user-table/user-table.component.html#L236)

v2 区分新查询、筛选与同一查询刷新，后者校正到有效页，保留可用位置。缩短数字按钮窗口仍须保留首末页和正常键盘焦点。验收同一页刷新、16→1、空→有、多页最后一页及 320px。无条件跳回首页会干扰桌面用户浏览。

### DR-011 · 键盘、建议与 Teams 收件人

人员及群组有隐藏于辅助技术的点击导出图标。建议的手动选择状态仅记录人员，下方向键对常数 10 取模，群组则有单独的链接。两处 Teams 链接直接插入邮箱。本轮对现有 URI 用标准 URL 解析器读取，`tester&market@abc.com.cn` 的收件人被截为 `tester`，按单个查询值编码后可完整往返。[人员导出与 Teams](../../src/app/components/common/user-table/user-table.component.html#L19) · [群组导出](../../src/app/components/common/group-table/group-table.component.html#L17) · [建议处理](../../src/app/components/common/navigation-bar/navigation-bar.component.ts#L147) · [Profile Teams](../../src/app/components/profile-view/profile-view.component.html#L272)

v2 使用具名原生操作元素、基于实际可选记录的单一选择机制，以及两处一致的收件人编码。正常 Tab、无选项 Enter、输入法确认、混合建议顺序和点击只触发一次都是回归条件。错误改动可能打断桌面快捷键或导致重复编码。URL 解析通过后仍须在获准的 Teams 客户端核对最终收件人，无需发送消息。

### DR-012 · 普通群组整表的性能

普通群组导出循环整个 `groupArray`，写入器随后映射并展开行、创建工作表、同步调用 `XLSX.write`。表格的 15 行分页及角色报表的 200 人门槛均未限制此分支。源码可以确定工作量随整份输入增长，尚无最旧设备发生停顿或超出预算的实测数据。[群组整表导出](../../src/app/components/common/group-table/group-table.component.ts#L166) · [Excel 写入器](../../src/app/service/download-excel.service.ts#L17)

接受新增 P4 场景。数据方提供最大代表性行数及字段宽度，QA 记录生成就绪时间、实际打开、完整行数及内存压力迹象。若只看“触发下载”会漏掉慢交付或进程被终止。任意设上限会截断桌面能力，切换服务端或工作线程也有契约或内存成本，均待测量和单独评估。

### DR-013 · 可重复的来源

基线 commit 可以定位版本历史，但锁文件、角色导出服务和关键回归用例本轮仍为未跟踪。基线路由守卫也与当前工作树不同。本轮对实际构建输入和两种重建输出分别生成摘要。摘要支持复核同一份内容，未归档的字节不能靠摘要恢复。[v1 基线](validated-design.md#L3) · [角色服务](../../src/app/service/group-members-export.service.ts) · [回归用例](../../src/app/components/common/user-table/user-table-filter.spec.ts)

v2 将本地重建与真实发布档案分开。发布方需要把三个可恢复版本与签认配置、包指纹和证据关联。误把本地包当作线上或回滚版本会让复原失效。实际生产基线、QA 候选与回滚 ID 尚无可信来源，交发布负责人补齐。

<a id="verification"></a>
## 本轮实测记录与证据边界

| 项目 | 独立核验结果 |
| --- | --- |
| 构建与打包 | 在当前输入的隔离副本运行 `npm run build -- --configuration=production` 和 `npm run build -- --configuration=qa,production`，均成功。初始包各约 1.80 MB，均超过 1.50 MB 告警预算，并有 `file-saver` CommonJS 告警。打包的 IIS 配置与输入文件相同，提取到的 API 基址分别指向回环端口 8443 和 7194。首次隔离构建因沙箱拒绝上层目录读取退出，获准重跑后的制品用于核验。 |
| 自动化测试 | `npm test -- --watch=false --browsers=ChromeHeadless` 使用本机无界面 Edge 158.0.4370.33，现有 Karma **135/135** 通过。退出时测试启动器强制结束了浏览器，命令退出码为 0。`node --test mock-server/group-members-export.test.js` **1/1** 通过。该模拟用例不验证真实身份或企业保护策略。 |
| 编译诊断 | Angular 及 TypeScript 对 `tsconfig.app.json` 的无输出诊断均为 0，spec 的 TypeScript 诊断为 0。把 `tsconfig.spec.json` 单独作为 Angular AOT 根执行，得到 **144 条错误诊断**。已配置的 Karma 构建默认使用 JIT，不能把 144 条记作 Karma 失败或宣称 spec AOT 已通过。[测试目标](../../angular.json#L162) |
| 源码与受控行为 | Angular 模板树有 5 个群组表头和 4 个数据格，人员表第 179、184 行为普通文本。实际组件方法复现逆序响应、同名异址合并和缩表空页。用模拟夹具核对所有者数量，用标准 URL 解析核对 Teams 收件人。受控图片检查使用原始打包 CSP、同一张 2×3 JPEG、桌面 Edge 和本机单页，未使用业务照片或账号。 |
| 待现场核验 | 尚未验证部署网关、真实登录/退出、受管 iPhone Edge 或 VoiceOver、部署服务的导出权限与标签、Teams 客户端最终接收方、企业文件传输策略及最大数据集性能。局部模板或合成图片的渲染结果不能替代整页真机验收。 |

### 供复审核对的 SHA-256 指纹

构建使用 Node 24.14.1、npm 11.11.0 和工作区已安装依赖。输入清单包含 152 个文件，覆盖 `angular.json`、`package.json`、`package-lock.json`、`proxy.config.json`、根目录三个 tsconfig，以及 `src/`、`mock-server/`。忽略依赖、输出、隐藏工具目录 `.claude`、`.git`、`.angular` 和非资产的说明性 MD/TXT，`src/assets/` 文件按原始字节计入。该快照没有额外的 Browserslist、Karma 或 PostCSS 独立配置。对于每个文件集合，将相对路径转为正斜杠并按字典序排序，每项依次写入 UTF-8 路径、NUL、原始文件 SHA-256 小写十六进制和 LF，再对整体取 SHA-256。制品以各自完整输出目录为根。

| 对象 | 版本或 SHA-256 |
| --- | --- |
| HEAD（含未提交内容的工作树另行取指纹） | `6f53b1e78f92c11f785cce22c30759ccab5742aa` |
| 本轮构建与测试输入集合 | `a17a023b16c96697444793eb977526b1ed87c8d6766800ca17acf1b2840786f8` |
| 依赖锁文件 | `e4e8ef6e8726b24df00cff039e6f2e546bbd62fa0fa19ce6ba1a5ea221ea79c7` |
| 本地 production 重建，18 个输出文件 | `e4d46ff7b46d7fc676730d9a75221eb62d10a65c80822569dc612b57aa26007e` |
| 本地 qa,production 重建，17 个输出文件 | `3650c9c38aefa1dd9851147a00be287e5da64223580e90dbef447cd90bccc78d` |

复审仍需决定登录责任、筛选角色报表的权威契约，以及角色主体和未知数量的业务约定。实际发布前还须取得设备、性能及已部署制品的证据。[v2 待确认事项与验收](validated-design-v2.md#acceptance)
