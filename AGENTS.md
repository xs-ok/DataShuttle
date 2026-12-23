# AGENTS.md

本文件是“数据穿梭（DataShuttle）”项目的协作约定，供后续参与的编码代理遵循。

## 电脑操作

- **非必要不使用自动电脑操作。** 自动点击、键盘输入、窗口切换、全局截图或图形界面自动化会抢占用户的前台操作，很影响正常工作；不要把它作为默认的检查或验证手段。
- 优先通过阅读源码、构建、日志、单元测试及隐藏进程中的COM自动化来验证。Word与Excel的功能测试优先使用隔离的隐藏实例和临时文档副本，不操作用户正在编辑的文档、窗口或Excel进程。
- 只有真实桌面交互本身必须验证，且无法通过程序化方式确认时，才可考虑使用自动电脑操作；应控制范围和时长，结束后关闭自己创建的窗口和进程并清理临时文件。
- 用户已打开的窗口按只读对待，不向其发送鼠标、键盘输入。

## 图标

- 缺少图标时，可从以下两个来源按需搜索和选用：
  - [Tabler Icons](https://tabler.io/icons)：线性图标，风格统一。
  - [IconPark](https://iconpark.oceanengine.com/official)：支持带颜色配置，适合需要实心、彩色或强调状态的图标，可按需要调整图标颜色。
- 搜索关键词使用英文，例如 `database`、`refresh`、`history`、`table`、`help`、`arrow-exchange`。
- 可以根据界面主题修改图标的描边或填充颜色，使两个来源的图标保持统一的视觉风格。当前配色定义在 [`src/DataShuttle/UI/Theme.cs`](src/DataShuttle/UI/Theme.cs)，主色为 `#2563EB`。
- 使用第三方图标时遵守其开源许可。

## 行尾与版本管理

- 行尾规则见`.gitattributes`：普通文本使用LF，`.cmd`、`.bat`使用CRLF；Office文档、图片、压缩包和程序集按二进制处理。
- 本仓库本地Git配置为`core.autocrlf=false`，行尾统一由`.gitattributes`管理。
- 供Windows PowerShell 5.1执行的脚本需要保留UTF-8 BOM，不要移除。
- `dist/`、`bin/`、`obj/`、`tests/tmp/`、本机日志等属于生成或临时内容，不提交；`AGENTS.md`需要随仓库跟踪。
