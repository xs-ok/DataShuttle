# Ribbon图标来源

“数据穿梭”功能区的按钮图标统一使用 [Tabler Icons](https://tabler.io/icons) 的 Outline 线性风格，并放在与主题一致的圆角色块上。按钮与图标的对应关系如下：

| 按钮 | 图标 | 来源 |
|---|---|---|
| 选择Excel | `file-spreadsheet` | https://tabler.io/icons/icon/file-spreadsheet |
| 切换Sheet | `table-shortcut` | https://tabler.io/icons/icon/table-shortcut |
| 更新数据 | `refresh` | https://tabler.io/icons/icon/refresh |
| 数据窗格 | `layout-dashboard` | https://tabler.io/icons/icon/layout-dashboard |
| 更新记录 | `history` | https://tabler.io/icons/icon/history |
| 突出显示 | `text-color`（蓝色圆角色块，使用突出显示的字体颜色） | https://tabler.io/icons/icon/text-color |
| 一键黑色 | `text-color` | https://tabler.io/icons/icon/text-color |
| 使用说明 | `help-circle` | https://tabler.io/icons/icon/help-circle |

`.svg`文件是Tabler Icons 3.61.0的原始描边源文件；`.png`是由对应SVG渲染出的白色透明字形，由`RibbonIcons.cs`按主题配色着色并合成到圆角色块上。程序logo使用`UI/Logo`下的独立品牌素材。

Tabler Icons使用MIT许可，许可原文见`LICENSE-tabler.txt`。
