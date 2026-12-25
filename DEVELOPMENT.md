# 开发、构建与发布

本文件面向开发者，用户安装与使用说明见 [README.md](README.md)。

## 项目结构与技术实现

```
DataShuttle/
├─ src/DataShuttle/
│  ├─ AddIn.cs                 COM 加载项、Ribbon 回调、任务窗格生命周期、Word 事件
│  ├─ ShuttleEngine.cs         引用扫描、插入、更新、定位、颜色、格式保留
│  ├─ DocumentStore.cs         用文档变量保存压缩后的 JSON 状态
│  ├─ ExcelReader.cs           通过隐藏 Excel 实例读取已保存的副本
│  ├─ Models.cs                文档状态、数据项、更新记录、引用标签 DS:
│  ├─ RibbonXml.cs             “数据穿梭”功能区 XML
│  └─ UI/                      WinForms 任务窗格、数据卡片、更新记录、图标
├─ installer/                  install.ps1 / uninstall.ps1 / *.cmd
├─ tests/                      Word COM 自动化冒烟测试、填充示例脚本
├─ samples/                    示例数据与示例报告
└─ build.ps1                   构建、暂存并生成发布 ZIP
```

**实现要点**

- 使用 C# 和 .NET Framework 4.8，自行实现 `Extensibility.IDTExtensibility2`、`Office.IRibbonExtensibility`、`Office.ICustomTaskPaneConsumer`，不依赖 VSTO 项目模板。
- `.docx`、`.docm`中正常新建的引用是富文本 Content Control：`Tag` 保存稳定 ID（`DS:{GUID}`），`Title` 保存数据名称提示。插件生成的每个`DOCVARIABLE`字段指向`DSV_<ID>`文档变量，字段代码携带同一稳定ID；这类字段在`.doc`与`.docx/.docm`中都会被识别（`.doc`中只识别字段），因此从`.doc`另存为`.docx`不会丢关联。新增引用先在`.docx/.docm`中尝试内容控件，即使处于兼容模式也不提前改成字段；只有Word拒绝`ContentControls.Add`时才使用字段。因此兼容模式允许内容控件时会走正常路径，不允许时仍能插入并更新，旧字段也继续保留并可与控件混排。更新始终按稳定ID定位，不调用全局查找替换。
- 文档状态（数据目录、来源指纹、更新时间、历史记录、颜色）经 UTF-8、Deflate 压缩、Base64 编码后，按 30 000 字符分块保存在 Word 原生 Document Variables 中。所有信息随 Word 文档一起保存，不使用外部数据库，也不依赖插件配置目录；旧版`.doc`中也已验证文档变量容量、保存、重开读取和更新。
- 更新前保存引用字体的名称、字号、粗体、斜体、下划线、颜色、突出显示等格式；替换文本或刷新字段后重新应用，避免整段格式被重置。`.doc`字段刷新时也验证了加粗、字号、下划线、固定颜色和突出显示行为。
- 第一阶段性能优化：`.xlsx`、`.xlsm` 的工作表名称通过 OpenXML 包内 `xl/workbook.xml` 与关系文件读取；`.xls`、`.xlsb` 回退到 Excel。一次 Word 运行期间复用同一个隐藏 Excel 实例，当前工作簿只有一个临时副本。`DocumentState.SourceStamp` 保存上次读取时的文件长度与 UTC 修改时间；命中当前工作表缓存时，直接在 Word 中回写 `Items` 的显示值，不再启动 Excel。缓存始终只覆盖当前文档选定的工作表，不预读或保留其他 Sheet 的数据快照。批处理结束后复用同一次引用扫描结果刷新窗格，并复用已加载的文档状态。
- Excel 实际读取（缓存未命中）仍使用临时副本，避免占用用户打开的工作簿，避免修改原列宽；当前仍会临时自动适配 A、B 列再读取 `Range.Text`，防止格式化的数字被窄列显示成 `####`。按计划，第二阶段的“仅 B 列、仅在读出 #### 时处理”尚未实施。
- 读取后严格校验 A 列：空名称、包含空格、重名等行会被跳过，并在更新后提示；不会静默覆盖已有数据。
- 任务窗格通过 `ICTPFactory.CreateCTP` 创建并与 Word 当前窗口关联；Win32 `GetDpiForWindow` 获取宿主实际 DPI，手动缩放所有绘制尺寸，适配高分辨率屏幕。
- 安装仅写入当前用户注册表 `HKCU` 与 `%LOCALAPPDATA%`，无需管理员权限。

**已验证项目**

- 12 项示例数据首次导入，货币、千位分隔、百分比、日期、文本显示格式正确。
- 同一项数据在段落和表格中引用 3 次，一次更新 3 处全部刷新；加粗和原字体颜色保留。
- 手动填写的相同旧值保持不变。
- 保存、关闭、重新打开后，数据目录、历史记录、附带引用的数值与格式都保留。
- 删除 Excel 中的行后，引用保留旧值并记录删除；行恢复后重新联动。
- 固定颜色不受“突出显示”和“一键黑色”影响；清除固定颜色后重新受两项命令控制。
- 在 Word 实际窗口中通过 Ribbon 选择工作簿、在任务窗格选择工作表、首次导入、双击卡片插入引用、修改 Excel 后更新、更新记录跳转等操作均已验证。
- v1.1.0 第一阶段优化：引擎回归 47 项检查、性能回归 20 项检查全部通过。本机 Word 16.0 与 12 项示例数据实测（4K、200% 缩放，仅供参考）：通过 OpenXML 读取工作表名称约 39 ms 且不启动隐藏 Excel；首次读取约 3.1 s；保存文件未变时缓存更新约 93 ms；Word 手动改值后的缓存恢复约 129 ms；同一路径保存新内容后更新约 355 ms 且复用原隐藏 Excel 进程；同一工作簿首次读取另一张表约 169 ms。正常关闭 Word 后，隐藏 Excel 进程已确认退出。
- v1.1.1 修复：数据卡片列表和更新记录列表在鼠标悬停时由整表重绘改为仅重绘前后两个受影响条目，消除所有条目一起闪烁的问题；悬停高亮、光标形态、双击和右键菜单行为保持不变。
- v1.1.2 调整：任务窗格默认逻辑宽度由 366 px 收窄为 320 px，减少占用宽度；顶部“数据源”与“上次更新”区域仍可完整显示。
- v1.1.3 图标：功能区八个按钮统一改用 Tabler Icons 的 Outline 线性图标（白线字形配主题色圆角色块），源文件和 MIT 许可保存在 `src/DataShuttle/UI/Icons`。
- v1.2.0 产品Logo：使用项目方提供的渐变飘带Logo，裁剪透明留白后保存至 `src/DataShuttle/UI/Logo`，并替换任务窗格标题区原有的占位Logo；裁剪后的SVG与透明PNG已嵌入插件，原始渐变保持不变。
- v1.3.0 数据卡片与工具栏：突出显示改用与一键黑色相同的图标并将色块改为突出显示的蓝色；副标题改为“数据穿梭，一键成章”；数据卡片压缩高度并改为名称/数值/字体颜色三区，新增字体颜色按钮（色条反映实际应用颜色，单击应用当前颜色并固定，双击打开带自动、主题颜色、标准色和其他颜色的色盘）；数据统计文字与背景一致；突出显示、一键黑色改为浅色圆角按钮；仅移除窗格最下方提示，双击与右键功能保持不变。
- v1.4.0 交互调整：功能区“数据”组中“数据窗格”与“更新数据”互换位置，现在依次为数据窗格、更新数据、更新记录；字体颜色色盘改为非模态浮层，点击色盘外部或按 Esc 自动收起；保留并验证了自定义固定颜色在 Word 外部改色后的恢复能力，单击面板颜色即可把全部关联引用重新设为自定义颜色。
- v1.5.0 旧版格式支持：按实际文档格式分流，`.docx/.docm`继续使用原生内容控件和原有逻辑；真实旧版`.doc`走独立字段载体，用带稳定数据ID的`DOCVARIABLE`字段与`DSV_<ID>`文档变量实现插入、定位、计数、更新、格式保留、突出显示、一键黑色和固定颜色。代码位于`ShuttleEngine.Legacy.cs`，不修改原路径行为；不主动提示转换为`.docx`。
- v1.6.0 双载体与颜色修复：`.docx/.docm`现在在一次扫描中同时读取内容控件与插件生成的`DOCVARIABLE`字段，真实`.doc`另存为`.docx`后可继续更新；另存后仍处于Word 2003兼容模式的`.docx`无法创建内容控件，新增引用会自动使用字段，兼容模式升级后可混合新旧载体，不自动转换文档。修复自定义颜色单击失效：双击打开色盘后用于防止双击误触发的抑制截止时间判断方向相反，导致之后单击长期被忽略；现在只在双击后的短保护窗口内抑制，窗口结束后单击会再次把该项数据的全部引用恢复为已固定的自定义颜色。
- v1.6.1 兼容策略与响应优化：`.docx/.docm`新增引用不再按`CompatibilityMode`预先改走字段，而是总是先尝试原生内容控件，只有Word拒绝时才自动回退为`DOCVARIABLE`字段；兼容原有双载体读取。颜色按钮的单击判定窗口由系统双击时间加余量（约540 ms）缩短为120\~180 ms，单击应用更跟手；双击仍打开色盘。
- v1.6.2 细节调整：数据卡片中间区的数值与“双击插入”由右对齐改为左对齐；“突出显示”和“一键黑色”成功后不再显示成功弹窗或面板状态横幅，仅保留Word状态栏文字，引用颜色变化本身作为结果反馈；没有可处理引用时才在窗格内提示。
- v1.6.3 保留底部横幅：“突出显示”和“一键黑色”仍不显示成功弹窗；任务窗格已打开时保留底部成功提示横幅，同时保留Word状态栏文字。两个功能统一到同一处理函数。
- v1.6.4 单击与双击折中：颜色按钮的短等待上限由180 ms调整为300 ms，下限仍为120 ms；本机双击判定等待由180 ms增至300 ms，减少两次点击间隔在180\~300 ms时先误应用颜色的情况，同时仍比原来的540 ms更快。
- v1.6.5 消除悬停闪烁：数据卡片列表与更新记录列表在鼠标悬停变化时不再调用原生`ListBox.Invalidate`走异步`WM_PAINT`，改为在鼠标事件中直接同步重绘前后两个条目区域到窗口绘图上下文；同时每个条目先完整绘制自身背景再画卡片。普通滚动、选择和窗口重绘仍由`OnDrawItem`处理，悬停外观与颜色按钮逻辑不变。
- v1.6.6 原子行重绘：v1.6.5直接向窗口绘制时仍会先擦背景、再画卡片和文字，高DPI下可能被显示器捕捉到中间状态而出现单个条目闪烁。现在每条受影响的条目先完整绘制到独立离屏位图（使用窗口实际DPI），再用一次`BitBlt`把成品像素复制到窗口；移动到的条目和移出的条目各自原子更新，不再显示中间空白或半成品画面。原`RepaintHover`失败时才退回异步局部刷新。
- v1.6.7 修正悬停文字虚影：v1.6.6用`Bitmap`和`Graphics.FromImage`绘制离屏行，其GDI HDC仍是96 DPI，而窗口/测试环境为200%，`TextRenderer`的点字号文字被画得过小并与旧内容重叠形成虚影。现在内存绘图面改为与目标窗口DC兼容的`CreateCompatibleDC`加`CreateCompatibleBitmap`，继承目标DC的DPI，文字、卡片和边距与原生`OnDrawItem`保持同样尺寸；仍用一次`BitBlt`原子复制。已在200% DPI离屏截图中对比悬停前后文字大小和清晰度。
- v2.0.0 一体化 WPS 支持：新增 WPS 文字原生 JS 加载项（`wps-addon`），与 Word 加载项合并到同一个 `DataShuttle-Windows-v2.0.0.zip` 安装包和同一个 `Install.cmd`；安装器同时安装 Word COM 加载项与 WPS 加载项，卸载器同时移除两者。WPS 版功能区使用彩色 SVG 图标，数据卡片使用手形指针；突出显示和一键黑色在功能区和任务窗格中直接执行并主动刷新文档视图，不再等待任务窗格轮询；WPS 版首个版本号为 2.0.0。新增“表格处理”分组及“样式调整”拆分按钮，Word 与 WPS 同步提供：将选中表格内的段落设为左右缩进0、特殊格式无、段前段后间距0、单倍行距，并取消“对齐到网格”和“自动调整右缩进”；下拉“样式配置”可设置表格高度、单元格内文字9种对齐方式、标题/正文的中文字体、西文字体、字号与加粗、重复标题行和三线格，配置保存在 `%APPDATA%\DataShuttle\table-style-config.json`，未配置的项目保持原样。

---

## 重新构建

需要 Windows 64 位、.NET 9 SDK、Node.js；纯构建不需要安装 Microsoft Office。项目已内置 `lib\office` 下的 Office 2013+ PIA 和 Extensibility 互操作程序集用于云端及干净环境构建；本机有 GAC PIA 时仍可回退使用。

```powershell
cd D:\GitCode\DataShuttle
dotnet build .\src\DataShuttle\DataShuttle.csproj -c Release
powershell -ExecutionPolicy Bypass -File .\build.ps1
powershell -ExecutionPolicy Bypass -File .\scripts\build-installer.ps1
```

`build.ps1` 会重新构建 Word 与 WPS 两个宿主组件（需要 Node.js 和已执行的 `npm install`），生成一体的 `dist\DataShuttle` 安装目录和 `dist\DataShuttle-Windows-v2.0.0.zip`。`scripts\build-installer.ps1` 需要 Inno Setup 6，使用 `installer\setup.iss` 生成 `dist\DataShuttle-Setup-v2.0.0.exe`；它会调用现有的 `install.ps1` 完成实际安装，并在完成页显示 WPS 首次信任提醒。

## 更新日志与发布

- 用户可见的变化记录在 [CHANGELOG.md](CHANGELOG.md)，当前版本从 2.0.0 开始记录；内部重构、构建和 CI 调整不写入更新日志。
- 推送 `v*` 标签会触发 `.github/workflows/release.yml`，由 GitHub Actions 在 Windows 云端构建安装包，并创建 GitHub Release，附带 `DataShuttle-Windows-v<版本>.zip`、`DataShuttle-Setup-v<版本>.exe` 和 `SHA256SUMS.txt`；不需要在本机构建后再手工上传。
- 版本号以 `src\DataShuttle\DataShuttle.csproj` 的 `<Version>` 为准；发版时仓库管理脚本会同步 `wps-addon/package.json`、`wps-addon/package-lock.json` 和 `CHANGELOG.md`，发布说明由 `scripts\release-notes.ps1` 从更新日志读取。

**开发说明：**

- 测试脚本 `tests\ShuttleEngineSmoke.ps1` 需要先在 `tests\tmp` 中准备好测试工作簿副本并编译 `tests\WordTestIo.cs`。当前测试通过 47 项检查。
- `tests\OptimizationSmoke.ps1` 验证第一阶段优化：OpenXML 工作表名称读取、隐藏 Excel 复用、单工作表指纹缓存、Word 手动修改后的缓存恢复、同路径文件更新失效，以及引擎释放后的 Excel 进程清理。当前通过 20 项检查。
- `tests\FillSample.ps1` 用实际引擎填充示例报告并验证 27 处引用。
- `tests\LegacyDocSmoke.ps1` 在隐藏Word中创建真实二进制`.doc`，验证字段插入、重开、引用统计、日期/货币显示值更新、格式保留、固定颜色、突出显示、一键黑色和文档状态保存。当前通过 25 项检查。
- `tests\LegacyUpgradeSmoke.ps1` 验证带插件字段的真实`.doc`在Word中另存为`.docx`后仍可识别；兼容模式`.docx`在内容控件被拒绝时自动使用字段，升级兼容模式后可与新内容控件混排，更新、格式保持、颜色命令和重开均正常。当前通过 28 项检查。
- `tests\ColorClickSmoke.ps1` 验证双击打开色盘并经过双击保护窗口后，单击颜色区仍会在短时间内应用已固定的自定义颜色。当前通过 1 项检查。
- `tests\HoverRepaintSmoke.ps1` 在短时测试窗口中读取两个列表的窗口像素，验证数据卡片和更新记录的悬停状态由离屏兼容DC+单次复制生效，并且离开后恢复原状。当前通过 1 项检查。
- 修改代码后请先关闭所有 Word 进程，再运行 `dist\DataShuttle\install.ps1` 更新已安装版本。

---

## 名称

- 中文名：**数据穿梭**
- 英文名：**DataShuttle**
- 版本：**2.0.0**（Word 与 WPS 一体化发行）
- 程序集：`DataShuttle.dll`
- Word 加载项 ProgID：`DataShuttle.AddIn`
- 任务窗格 ProgID：`DataShuttle.PaneHost`
- 引用内容控件标签前缀：`DS:`
- 旧版`.doc`引用字段：`DOCVARIABLE DSV_<ID>`（域类型`wdFieldDocVariable`）
- 文档状态变量前缀：`DSM_STATE_`
