v4 适合作为定稿候选。 手机宽表局部横滑、保留现有全部筛选，以及 Windows 11 Edge 与受管 iPhone Edge 共用组件的方向已经明确。正式签批还差两项，已写入 [v4 技术设计](C:/Users/lxzxc/workspace/ui/docs/design/validated-design-v4.md)。
签批前要补齐	负责人及所需证据
登录与 API 授权	身份与发布方确认由 SPA 还是网关发起登录，并将证据对应到实际 QA 的 UI/API 版本。在受管 iPhone 和 Windows 11 上证明登录后能回到原记录、查询和片段，获准读取成功，无权读取被拒绝，退出后旧身份失效。本地优化 QA 包仍指向回环地址，尚不能证明手机可达。
筛选角色报表契约	API 与数据负责人签认谁可导出、200/201 人边界依据哪个权威计数、缺少人员标识或成员明细时如何处理，以及文件需要何种标签、加密和交付限制。契约签认后可解除设计阻塞，实际服务与受管设备验收通过后才能解除发布阻塞。


其余不确定项已有明确时点。相关模块实施前确认历史保留政策、照片在实际 CSP 下的解码与内存表现，以及群组唯一标识、角色主体和 Excel 空值语义。上线前完成真机筛选与键盘操作、VoiceOver、Teams 收件人、最大工作簿和回滚演练。这些事项无需全部提前到设计签批。

本轮优化 QA 构建通过，桌面 Edge 测试 135/135、导出模拟测试 1/1 通过。初始包为 1.80 MB，超过 1.50 MB 告警值。六项跨模型意见中，2 项接受、4 项部分接受，依据和验收条件已记录在[跨模型评审处置矩阵](C:/Users/lxzxc/workspace/ui/docs/design/cross-model-review-resolution.md)和[更新后的验证计划](C:/Users/lxzxc/workspace/ui/docs/design/validation-plan.md)。


| 优化项 | 当前设计 | 建议设计 |
|---|---|---|
| 最大并发数 | 4 | 保持 4 |
| HTTP Timeout | 无 | 15 秒 |
| 请求链超时保护 | 无 | 增加 |
| Profile 256 优先级 | visible | **high** |
| Org Tree 可见头像 | visible | visible |
| 预加载头像 | prefetch | prefetch |
| 256 独立预留槽位 | 无 | 暂不实施，先验证 |
| 正常缓存 TTL | 1 小时 | 保持 |
| LRU | 400 | 保持 |
