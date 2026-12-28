# Windows 11 与 iPhone Edge 页面适配初步提案

**手机端采用宽表局部横滑，保留当前页面提供的全部列和筛选项。** 移动端以 iPhone 真机上的 Microsoft Edge 验收，桌面端以 Windows 11 上的 Edge 回归现有操作。

## 设计与改动范围

沿用现有 Angular 21.2.25、TypeScript 5.9.3、Bootstrap 5.3.8 和 `AppModule`。两端共用组件、路由、筛选模型和后端 API，通过模板和样式适配可用宽度。

| 区域 | 项目现状 | 拟实施改动 |
| --- | --- | --- |
| 人员表和群组表 | 横向滚动设在 `<table>` 本身，筛选输入框和下拉框位于表头。人员表的 Contact 列最小宽度为 280px。 | 1.将 `overflow-x: auto` 放到宽度受父容器约束的表格外层。让表头、筛选框和数据行一起横滑并保持列对齐。标题、操作菜单和分页留在容器外。各页面沿用原有的列可见性和筛选配置。[人员表](src/app/components/common/user-table/user-table.component.html) · [群组表](src/app/components/common/group-table/group-table.component.html) 2.Export user table, grou table button在iphone上能否做成可控制的开关，在允许的情况导出button可以点击导出excel 文件|
| 导航与搜索建议 | 搜索面板固定为 800px，窄屏上可能超出可见区域。 | 桌面保留 800px 的展开宽度，窄屏以实际可用空间为上限。为长姓名、邮箱和群组名留出换行空间，确保打开软键盘后仍能点选建议。iphone上能否采用自适应宽度 + 最大宽度限制（Responsive Width + Max Width 的方案[导航模板](src/app/components/common/navigation-bar/navigation-bar.component.html) |
| 页面滚动与详情 | 根元素启用了横向滚动，`body` 和主内容区又设置了溢出裁切。 | 从表格外层向上检查造成溢出的元素，按需调整窄屏布局。页面保持纵向滚动，横向手势仅移动宽表。检查菜单、详情提示和按钮在触屏上能否点开和关闭。[全局样式](src/styles.css) |

## 验收标准

| 场景 | 通过条件 |
| --- | --- |
| iPhone Edge 竖屏与横屏 | 人员表和群组表都能滑到最后一列，表头与数据对齐。可操作最右侧的链接或按钮。横滑时导航、标题和分页位置稳定，页面整体没有横向溢出。 |
| 全部筛选 | 对照同一页面在 Windows 11 上提供的筛选项，逐项输入、选择和清除，再组合两个条件。两端结果一致。横滑、收起软键盘或旋转设备后，已选条件和结果保持一致。 |
| 搜索与详情 | 在 QA 准备对应记录，分别输入或粘贴 `abs'test tester user`、`test/sale@abc.com.cn` 和 `tester&market@abc.com.cn`。验证能找到预期记录，点选建议及搜索结果都能打开正确详情。 |
| 登录与导出 | 在 iPhone Edge 完成单点登录并回到应用。从有权限的人员或群组页面导出 Excel，按企业策略保存或分享，打开文件核对内容及适用的分类标签。 |
| Windows 11 回归 | 用桌面 Edge 和同一批 QA 数据复测。桌面列宽和布局符合现有表现，鼠标、Tab 键和回车键可完成搜索、筛选、分页及进入详情等原有操作。 |

## 实施与验证顺序

1. 在同一 QA 数据集上记录 Windows 11 的表格列、筛选项和预期结果。确认测试 iPhone 可通过 HTTPS 访问 QA 站点和 API，且 QA 登录回调地址有效。
2. 先改两张共用表的滚动边界，再处理搜索建议面板。用窄屏和桌面宽度分别检查布局，并用 iPhone 验证软键盘和触摸交互。
3. 运行 `npm run build` 和 `npm test -- --watch=false`。按上表完成真机与桌面回归，记录设备、系统和 Edge 版本、通过项及失败项。

微软支持最近两个 iOS 主版本上的 Edge。建议覆盖企业在该范围内实际部署的最旧组合和当前组合，具体版本以设备清单为准。[Microsoft Edge 支持的操作系统](https://learn.microsoft.com/en-us/deployedge/microsoft-edge-supported-operating-systems)

目前已核对源码和项目配置。构建、自动化测试及双平台验收均待实施后执行。软键盘弹出后的可操作区域、登录回跳和受管设备上的文件导出仍需真机验证。
