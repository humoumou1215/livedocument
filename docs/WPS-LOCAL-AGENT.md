# Windows WPS 表格：安装时一次授权

0.1.2 工程预览。真实 Windows WPS 加载项后台启动和多工作簿 API 尚待实机测试。
普通 `livedoc wps install` 不会开启这项授权。

## 仅首次安装

由 Windows 用户在确认信任本机 Agent 后执行：

```cmd
livedoc start
livedoc wps install --trust-local-agent
```

完全退出并重启 WPS。仅打开普通浏览器页面不会启动 WPS；文件未打开时，
Agent 应告诉用户在 WPS 表格里打开它。安装授权适用于本机 Windows 用户下
**所有已打开的 WPS 工作簿**（包含后来打开的工作簿），没有配对码、逐文档
确认或逐操作审批。这个授权不会将任何程序连接到互联网，也不启用远程访问。
普通任务不需要打开 “Connect CLI” 面板。换版本后请先停止旧 runtime，再启动新版本。

## Agent 调用

`livedoc skill` 会输出随包安装的 Skill；`livedoc wps op --help` 显示当前版本支持的参数。

```cmd
livedoc targets
livedoc wps op --target TARGET --kind workbooks
livedoc wps op --target TARGET --kind sheets --book BOOK
livedoc wps op --target TARGET --kind read --book BOOK --sheet Sheet1 --range A1:B2
livedoc wps op --target TARGET --kind write --book BOOK --sheet Sheet1 --range B2 --values-file values.json
livedoc wps op --target TARGET --kind read --book BOOK --sheet Sheet1 --range B2
livedoc wps logs
```

`TARGET` 取自 `targets` 中 `mode: local-wps` 的实例，`BOOK` 取自
`workbooks`。同名工作簿也不要靠名称猜。若目标消失或句柄过期，重新查询；
不要把旧 ID 用到其他目标。示例 `values.json` 内容为 `[[123]]`。
读写指定区域，不改变当前选区；`selection` 只支持活动工作簿。
每次最多 5,000 个单元格。允许数值、布尔值和普通文本；不允许公式、清空、
删除、打开新文件、另存、保存、关闭、运行任意脚本，或访问 Writer／PPT。
旧的 `exec` 不接受 `local-wps` 实例；需要使用 `exec` 的旧用户仍可手动配对审批。

## 审计和撤销

`livedoc wps logs` 返回审计文件路径。JSONL 记录调用时间、会话、工作簿 ID、
工作表、区域、动作和结果状态，工作簿清单调用也记录文件名和 ID 的对应。
不记录单元格数据、令牌或脚本。审计文件属于本机用户，并不是防篡改存储。
日志在发出调用前不可写时，操作拒绝；超时或无法记录结果时不要自动重试写入。
同一个 Windows 账号下能读本地 Runtime 状态的程序都属于同一信任边界。

`livedoc wps revoke` 撤销授权，`livedoc wps uninstall` 同时撤销并移除加载项注册。
撤销不回滚已执行的写入，也不能保证中止已经发到 WPS 的操作。
