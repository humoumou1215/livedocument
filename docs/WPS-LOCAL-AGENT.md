# Windows WPS 表格：一次安装授权，之后直接协作

这是 npm `next` 渠道的工程预览。跨平台 CI 使用模拟 WPS；
真实 Windows WPS 后台启动和原生工作簿对象仍需实机验收。不要先在生产文件上试。

## 从一句话开始

在**能在 Windows 本机运行终端**的 Agent 中，发这句话：

> 用 @humoumou/livedocument 预览版帮我把 WPS 里打开的「试验.xlsx」中
> Sheet1 的 A1:A3 求和写进 B1，并读回确认。没有工具就从 npm 安装，
> 用 livedoc skill 了解用法；缺 WPS 授权时告诉我怎么做。

Agent 可检查 Node、安装 CLI、启动 runtime、读取 Skill、识别工作簿和执行；
用户只需在首次安装时决定是否信任，以及打开所需文件。不把文档上传到 npm，
也不用把工作簿配对给 Agent。普通网页聊天窗口若无法调用 Windows 终端，
即使用户本机装了 CLI，也不能直接用它。

## 安装和使用

以下命令分别运行。只有用户本人运行安装授权命令。

```cmd
npm install -g @humoumou/livedocument@next --registry=https://registry.npmjs.org
livedoc --version
livedoc skill
livedoc start
livedoc wps doctor
livedoc wps install --trust-local-agent
```

首次安装或升级后，先保存其他文档，再通过 WPS 的退出功能完全退出并重开表格。
如果只关闭窗口但任务管理器里还有 WPS 表格进程，插件可能没重载。
如果运行时的端口更改，也需要更新注册。
如果曾装过之前仅支持字面值写入的本地预览，升级后须确认新权限一次。
这个授权覆盖本机该账号下所有已打开和后来打开的 WPS 工作簿，
但单次脚本必须指定一个工作簿，不需要逐文件或逐操作审批。

```cmd
livedoc wps doctor
livedoc wps op --target TARGET --kind workbooks
livedoc wps run --target TARGET --book BOOK --file script.js
```

TARGET 来自 doctor，BOOK 来自该目标的工作簿列表。关闭再打开同一个文件也要重新查询 ID；
同时打开两个同名文件时，先隔离目标，不要按文件名或列表位置猜。脚本写法见 `livedoc skill`；
`livedoc wps run --help` 显示参数。脚本在 CLI 中的隔离 JavaScript 引擎执行，
只通过经过校验的桥接调用所选工作簿，不把代码交给 WPS 加载项求值。
本版支持获取工作表名、选区地址、区域值和基本数字格式；没有开放全部原生 API。
支持的数字格式是 `General`、`0`、`0.00`、`#,##0`、`#,##0.00`、`0%`、
`0.00%`、`yyyy-mm-dd` 和 `@`。每个区域最多 5,000 单元格，单脚本最多
64 次操作（不含启动时的工作簿核验）。不支持打开、保存或关闭文件，也不写入公式。

## 异常排查

| 现象 | 下一步 |
| --- | --- |
| npm 装完但找不到 `livedoc` | 重新打开终端，运行 `where livedoc` 和 `npm prefix -g` 检查 PATH；不要粘贴两条命令到同一行。 |
| 运行时无法连接或版本旧 | 运行 `livedoc wps doctor`。必要时停止旧版本再启动。启动不了用 `livedoc serve` 查看端口或权限错误。 |
| 已授权但没有 WPS 目标 | 打开 WPS **表格**，彻底退出再启动，期间保持 runtime 运行；查看 [WPS 加载项可用性](https://open.wps.cn/documents/app-integration-dev/wps365/client/wpsoffice/jsapi/addin-api/wps-addin-availability)。doctor 不能证明当前 WPS 版本支持加载项。 |
| 找不到文件、同名文件、工作簿 ID 失效 | 重新列出工作簿，找不到时请用户打开。同名时请用户确认，不能退回当前活动窗口。若提示宿主未提供工作簿生命周期事件，记下 WPS 版本并报告；不要以文件名或列表位置代替 ID。 |
| 工作表保护、API 不可用 | 查准确的工作表名和保护状态；不自动解除保护或改走手动脚本。 |
| 超时、连接断开、脚本失败或审计结果写失败 | 可能有部分改动；先查看目标和数据，再决定是否需要重做。不要把一次脚本当作事务。 |

`livedoc wps logs` 返回 JSONL 审计文件路径。记录时间、目标、工作簿 ID、
涉及范围、脚本 SHA-256 和结果状态，不记录代码、数据或凭据。不保证防篡改。
`livedoc wps revoke` 立即撤销授权；`livedoc wps uninstall` 还会移除注册。
撤销不能回滚已执行的写入，也不能保证中断已经送入 WPS 的调用。同一个 Windows
账号下能读本地 Runtime 状态的程序属于同一信任边界。


### WPS 保存状态不明确时的列表

`livedoc wps op --target TARGET --kind workbooks` 在正常状态下仍返回
`result: [{id, name}, …]`。保护开启时，返回 `result` 对象，
`reason` 为 `SAVE_PENDING`：

- `status: "non-actionable"`：宿主报告了一份显示名快照。无工作簿 ID，
  不能执行读写；无法安全显示的名称为 `null`。名称可能重复。
- `status: "empty"`：宿主这次报告零本；不代表保存已结束。
- `status: "unavailable"`：宿主无法提供一致或有界的列表。不等于零本。

这份快照只读取当前宿主报告的列表和显示名，不读取路径或单元格，不更新
工作簿 ID，也不解除保存保护。完成保存后，应重新列出目标；若已取消但
仍被阻挡，不要自动重试或回放。只有用户决定时才完整退出并重开 WPS 表格，
然后重新获取目标和工作簿 ID。
