# 听写台（dictation-helper）

一个 Windows 桌面听写工具：按单元朗读词表，支持重复朗读、间隔倒计时、语音说"好了"自动跳过、随机顺序、中英双语。**工具本身不含任何词表或教材内容**，词表由使用者在本地准备。

## 文件说明

| 文件 | 作用 |
|---|---|
| `dictation.ps1` | 听写台主程序（PowerShell + WinForms），读取本地 `vocab.json` 运行 |
| `pregen_tts.py` | edge-tts 音频预生成脚本，被主程序后台调用，生成一次后本地缓存 |
| `build_vocab.py` | 从本地教材 markdown 抽取词表，生成 `vocab.json`（示例逻辑，需按自己教材核对） |
| `vocab.template.json` | 词表结构模板（仅虚构占位示例） |

## 准备本地词表（不入库）

1. 参照 `vocab.template.json` 的结构，把你自己获取正版的词表整理成 `vocab.json`，放在本目录。
2. 中文词表：`units` 下每个单元是字符串数组。
3. 英语词表：`type` 为 `en`，每个单元是 `{ "en": "单词", "zh": "释义" }` 数组。
4. `vocab.json`、`vocab_raw.txt`、`voice_cache/` 均已在 `.gitignore` 中屏蔽，不会提交到仓库。

## 运行方式

在本目录打开 PowerShell：

```powershell
powershell -NoProfile -STA -ExecutionPolicy Bypass -File .\dictation.ps1
```

- 也可以做一个 `.bat` 启动器双击运行（隐藏控制台窗口）。
- 首次使用自然语音需联网合成音频，之后走本地缓存；不可用时可切回系统语音。

## 常用操作

| 操作 | 方式 |
|---|---|
| 重复当前词 | 快捷键 `R` |
| 跳过当前词 | 快捷键 `N` |
| 暂停 / 继续 | 空格键 |
| 结束听写 | `Esc` |
| 语音跳过 | 说"好了 / 下一个 / 写完了"等 |

## 自定义说明

- **册别名称**：下拉项由 `vocab.json` 的 `books` 键名自动生成；如自定义了键名，在 `dictation.ps1` 的 `Parse-Command` 中补充对应识别关键词。
- **语音音色**：在主程序语音选择处切换；系统语音名可在脚本开头配置。
- **词表生成**：改教材后运行 `python build_vocab.py` 重新生成 `vocab.json`；映射表需按自己教材重新核对。

## 合规提示

词表内容须来自正版教材，仅限家庭个人学习使用，不得随仓库分发或用于商业用途。
