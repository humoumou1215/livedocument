# WPS 表格设置

Windows 和 macOS 使用同一个[本机一次授权流程](WPS-LOCAL-AGENT.md)，没有手动配对备用入口。仅登记 WPS 表格；WPS 文字与演示当前不支持。Microsoft Office 的[独立配对流程](OFFICE.md)不变。

升级前先保存文件并完全退出 WPS。用 `livedoc wps install --dry-run` 预检（不写入、URL 已脱敏）；`livedoc wps install --trust-local-agent` 由本机用户执行，替换当前账号中 Live Document 的旧注册，只保留表格授权注册，并备份原配置。其他加载项不变。已具备同范围授权时，普通 `livedoc wps install` 仅修复注册，不会生成新授权。

macOS 既往实测过旧版配置加载，尚未实测本版一次授权后的后台连接及工作簿事件。若宿主不能加载或无法安全识别工作簿，记录版本和 `livedoc wps doctor` 状态，不回退到旧配对。撤销用 `livedoc wps revoke`；撤销并移除注册用 `livedoc wps uninstall`。

## 预检结果

`registration.status` 区分 `missing`、`needs-update` 和 `up-to-date`。
`registration.entries` 列出相关条目、不同的属性名或待移除的旧注册。
`changed` 仍表示 XML 字节变化（包括格式）。预检不写入；
`preview` 仅含托管表格条目，隐藏 URL，不能用于安装。
