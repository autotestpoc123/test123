# MSIMC 设备审计的 Windows 例外规则

## 已确认的业务规则

采用方案 A。MSIMC 所有用户继续允许使用 iPhone。只有部门为 `test BU` 的用户，或账号为 `abconwer1`、`abconwer2` 的用户，额外允许使用 Windows。按每条设备记录独立判断。其他平台沿用现有判定，MSMS、MSBIC 和邮件日志分析保持不变。

| 身份有效的 MSIMC 用户 | iPhone | Windows | Android、Mac、iPad 等其他平台 |
|---|---|---|---|
| `test BU` 成员 | 允许 | 允许 | 违规 |
| 其他部门的两个指定账号 | 允许 | 允许 | 违规 |
| 其他用户 | 允许 | 违规 | 违规 |

## 建议的实现

在 [device-msimc 任务](../../../analysis_task_config.psd1#L100) 中维护 `DevicePlatformExceptions`，由 [Invoke-AuditLog.ps1](../../../Invoke-AuditLog.ps1#L469) 仅向 MSIMC 设备任务传递。保留任务现有启用状态。例外配置缺失或停用时，Windows 按原规则审计。

相比把账号写死在脚本中，任务配置便于维护名单。相比多个 BU 共用规则，MSIMC 专属函数可以将变更限制在[现有 MSIMC 分支](../../../wecom_devicelog_analysis.ps1#L195)内。

1. 保留平台非空校验、身份映射和 LDAP 验证。无法识别的记录计入 `SkippedIdentityCount`，有效记录先计入 `AnalyzedRecordCount`，再判断平台。
2. 继续允许 `ios(iphone)`。只有 `windows` 才检查例外，部门或账号任一命中即允许。其余有效记录进入违规集合，沿用原有 CSV、摘要和邮件流程。
3. 保留全员身份无效时的失败保护。至少有一条有效记录且违规数为零时，生成无违规摘要并发送无违规邮件。当前分支在计数前跳过 iPhone，需调整顺序才能正确处理这种情况。

## 字段匹配约定（待实际导出样例核对）

- 账号建议使用原始 WeCom `Account`，身份映射继续用于验证。字段去除首尾空格后忽略大小写，精确匹配。空值不命中相应条件。
- 部门建议沿用 MSIMC 解析规则。单独的 `test BU` 直接匹配，路径取第二段。因此 `Company/test BU/Team A` 也会命中，`Company/test BU 2` 不命中。
- 代码及本地样例中的 iPhone 值为 `ios(iphone)`。在实际导出确认前，不增设 `ios(phone)` 别名，也不使用 iOS 前缀匹配，以免放行 iPad。

## 关键验收用例

| 输入 | 预期 |
|---|---|
| 同一指定账号分别使用 Windows、iPhone、Android | 已分析 3 条，只有 Android 进入违规报告 |
| 有效记录全部为 iPhone 或获准的 Windows | 已分析数等于有效记录数，违规数为 0，发送无违规邮件 |
| 普通用户属于 `test BU 2`，或账号为 `abconwer10` 且不在例外部门 | Windows 仍违规 |
| 所有账号均无法识别，即使全部使用 iPhone | 分析失败，不发送无违规邮件 |
| 例外配置缺失或停用，或相同名单出现在 MSMS、MSBIC | 不新增 Windows 例外 |
