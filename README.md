# Office 2010 激活弹窗自动关闭工具使用说明

这个工具用于在后台自动关闭 Office 2010 的激活向导弹窗。

适用场景：

- 打开 Word、Excel、PowerPoint、Visio 等 Office 组件时，会反复弹出激活向导
- 你只想让它自动关闭这个弹窗，不改 Office 本体

## 一、直接使用

如果你的弹窗标题也是 `Microsoft Office 激活向导`，通常直接就能用。

使用步骤：

1. 双击 `start-close-office-popup.vbs`
2. 打开 Word、Excel、PowerPoint、Visio 或其他 Office 组件
3. 如果弹出激活向导，它会闪一下，然后自动关闭

如果以后想停止这个工具，双击：

- `stop-close-office-popup.cmd`

## 二、第一次建议先测试

如果你想先确认脚本是否正常工作，建议先用调试启动方式：

1. 双击 `start-close-office-popup-debug.cmd`
2. 会弹出一个 PowerShell 窗口
3. 保持这个窗口不要关闭
4. 再打开 Office，让激活向导弹出来
5. 如果关闭成功，窗口里会出现类似这样的日志：

```text
[INFO] Closed window with rule 'Close Office activation wizard' -> Microsoft Office 激活向导 [WINWORD]
```

如果看到了这类日志，就说明工具已经正常生效。

平时使用时，不需要调试窗口，直接使用：

- `start-close-office-popup.vbs`

## 三、如果默认规则对你无效

不同电脑上的 Office 版本、系统语言、弹窗标题可能不完全一样。

如果默认规则没有生效，请按下面步骤自己抓一次窗口标题：

1. 先把那个弹窗打开一次
2. 双击 `inspect-office-windows.cmd`
3. 工具会生成两个文件：
   - `office-window-snapshot.txt`
   - `office-window-snapshot.json`
4. 打开 `office-window-snapshot.txt`
5. 找到那个弹窗对应的一行，记下它的窗口标题
6. 编辑 `office-popup-rules.json`

## 四、如何修改规则

规则都写在：

- `office-popup-rules.json`

默认配置类似这样：

```json
{
  "pollIntervalMs": 800,
  "rules": [
    {
      "name": "Close Office activation wizard",
      "enabled": true,
      "processNames": [
        "MSACCESS",
        "WINWORD",
        "EXCEL",
        "POWERPNT",
        "VISIO",
        "ONENOTE",
        "OUTLOOK",
        "INFOPATH",
        "WINPROJ",
        "MSPUB",
        "GROOVE"
      ],
      "titleEquals": [
        "Microsoft Office 激活向导"
      ]
    }
  ]
}
```

最常改的是这两个字段：

- `processNames`：要监控哪些 Office 程序
- `titleEquals`：窗口标题完全等于什么时才关闭

如果你的弹窗标题不是完全固定，可以把 `titleEquals` 改成 `titleContains`，例如：

```json
{
  "name": "Close custom Office popup",
  "enabled": true,
  "processNames": [
    "WINWORD"
  ],
  "titleContains": [
    "激活向导"
  ]
}
```

修改保存后，脚本会自动读取新配置。  
如果你想稳一点，也可以手动重启一次：

1. 双击 `stop-close-office-popup.cmd`
2. 双击 `start-close-office-popup.vbs`

## 五、日志怎么看

运行日志会写到：

- `office-popup-closer.log`

你可以用它确认：

- 工具有没有启动
- 有没有命中规则
- 有没有报错

关闭成功时，日志通常会出现：

```text
[INFO] Closed window with rule '...' -> 弹窗标题 [进程名]
```

## 六、开机自动启动

如果你想登录 Windows 后自动生效，可以把下面这条命令加入当前用户启动项：

```text
wscript.exe "你的目录\start-close-office-popup.vbs"
```

例如：

```text
wscript.exe "E:\Project\office2010-popup-closer\start-close-office-popup.vbs"
```

常见注册表位置：

`HKEY_CURRENT_USER\Software\Microsoft\Windows\CurrentVersion\Run`

## 七、建议保留哪些文件

正常使用时，建议至少保留这些文件：

- `close-office-popup.ps1`
- `office-popup-rules.json`
- `start-close-office-popup.vbs`
- `stop-close-office-popup.cmd`
- `stop-close-office-popup.ps1`
- `inspect-office-windows.cmd`
- `inspect-office-windows.ps1`

如果你需要排错，也建议保留：

- `start-close-office-popup-debug.cmd`

## 八、常见情况

### 1. 弹窗闪一下就消失

这是正常现象，说明工具已经命中规则并把弹窗关掉了。

### 2. Word 可以，Excel / PowerPoint / Visio 不行

这通常说明这些程序的弹窗标题和默认规则不完全一致。

做法：

1. 打开对应程序的弹窗
2. 运行 `inspect-office-windows.cmd`
3. 查看 `office-window-snapshot.txt`
4. 按实际标题修改 `office-popup-rules.json`

### 3. 启动后完全没反应

先用 `start-close-office-popup-debug.cmd` 启动，然后查看窗口输出和 `office-popup-closer.log`。

