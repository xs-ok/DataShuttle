# 数据穿梭 · WPS 文字加载项

版本：**2.0.0**（WPS 版从 2.0.0 开始，与 Word 加载项独立安装、共享文档协议）

## 当前实现

- `static/ribbon.xml`：功能区“数据穿梭”选项卡和 9 个按钮，位于“视图”之后；
- `static/images/*.svg`：由原 Tabler 线性图标与主题渐变色块生成的彩色 SVG 图标，WPS 功能区优先使用矢量图避免缩放发虚；
- `static/ui/taskpane.html`、`taskpane.css`、`src/ui/taskpane.js`：HTML 任务窗格，包含数据源卡片、工作表选择、更新、搜索、三区数据卡片、字体颜色按钮/色盘、更新记录、底部状态横幅；
- `src/core/codec.js`：与 Word 版一致的文档变量编码（JSON → 原始 Deflate → Base64 → 30000 字符分块，时间字段为 `/Date(ms)/`）；
- `src/core/workbook.js`：基于 SheetJS 读取本地 `.xlsx/.xlsm/.xlsb/.xls` 的已保存显示值，处理货币、百分比、中文日期等格式；
- `src/core/engine.js`：引用扫描、插入、更新、计数、定位、固定颜色、突出显示、一键黑色、历史记录和缓存指纹；
- `src/ribbon/ribbon.js`：WPS 功能区回调，打开/复用任务窗格并通过 `PluginStorage` 把按钮命令发送给窗格。

交互细节：数据卡片用 `cursor:pointer` 与 `user-select:none` 呈现手形并避免拖选文字；突出显示和一键黑色在功能区回调中直接调用引擎并刷新文档视图，在窗格中则用 `ScreenUpdating`/`View.Refresh` 包裹执行，不再依赖后台窗格的定时轮询才生效。

## 一体化发布

仓库根目录的 `build.ps1` 会同时打包 Word 与 WPS 组件，生成 `dist\DataShuttle-Windows-v2.0.0.zip`。安装包里的统一 `Install.cmd` 会安装 Word COM 加载项和 WPS 文字加载项；统一 `Uninstall.cmd` 会同时移除两者。

## 表格处理

“表格处理”分组提供“样式调整”拆分按钮。选中一个或多个表格（或将光标放在表格中）后点击按钮，会把表格内所有段落的左右缩进设为0、特殊格式设为无、段前段后间距设为0、行距设为单倍行距，并取消“如果定义了文档网格，则对齐到网格”和“如果定义了文档网格，则自动调整右缩进”。下拉菜单中的“样式配置”可设置表格高度、单元格内文字9种对齐方式、标题/正文的中文字体、西文字体、字号（支持中文字号名与磅值）与加粗、重复标题行和三线格；每个项目可单独清空，也可全部清空。配置保存在 `%APPDATA%\DataShuttle\table-style-config.json`，Word 与 WPS 共用；未配置的项目在样式调整时保留原样式。

文档状态和引用载体优先与 Word 版互通：

- `.docx` 内容控件：`Tag=DS:{GUID}`、`Title=数据穿梭：名称`；
- 文档变量：`DSM_STATE_0000` 起的分块；
- `.docx/.docm` 插入内容控件；真实旧 `.doc` 使用 `DOCVARIABLE DSV_<ID>` 字段配合文档变量，`.docx/.docm` 也兼容读取已有的插件字段。

## 开发与构建

```powershell
cd D:\GitCode\DataShuttle\wps-addon
npm install
npm test
npm run build
```

构建生成：

- `dist/DataShuttleWps_2.0.0/`：可加载的 WPS 加载项目录；
- `dist/publish.xml`、`dist/install.ps1`、`dist/Install.cmd`：本地安装器；
- `dist/DataShuttle-WPS-Windows-v2.0.0.zip`：便携安装包；
- `samples/`：带公式缓存结果的示例工作簿和示例文档。

## 安装到本机

关闭有窗口的 WPS 后运行 `dist\Install.cmd`，或运行 `dist\install.ps1`。安装器会：

1. 把 `DataShuttleWps_2.0.0` 复制到 `%APPDATA%\kingsoft\wps\jsaddons`；
2. 在 `%APPDATA%\kingsoft\wps\jsaddons\publish.xml` 中合并本加载项条目，不覆盖其他加载项。

WPS 安全机制：首次加载会弹出“加载项 DataShuttleWps 首次加载，是否信任？”，点“确定”后通常需要完全退出并重新启动 WPS 才会出现“数据穿梭”选项卡；信任状态保存在 `%APPDATA%\kingsoft\wps\jsaddons\authaddin.json`。

## 验证状态

- `node --test tests/*.test.mjs`：5 组核心测试通过（状态编解码、SheetJS 缓存值/货币/中文日期、校验规则、样式配置、引擎更新与颜色规则）；
- 已在 WPS Office 12.1.0.29670 上实测：加载项注册、首次信任提示、重启后“数据穿梭”自定义选项卡显示；
- 已在 WPS 12.1.0.29670 加载项内用真实二进制`.doc`验收：导入、插入字段引用、更新、固定颜色、突出显示、一键黑色、定位、保存重开；
- 任务窗格在 WPS 内的完整点击流程（选文件、更新、插入、色盘等）仍需在真实 WPS 中逐项验收，当前先用 Headless Edge 的 320px 视口验证了页面布局和基础渲染。

## 已知边界

- 纯 JavaScript 读取器不执行公式重算，只读取工作簿保存时的显示结果；对于没有缓存值的公式单元格（例如部分由脚本生成的文件），应先在 Excel/WPS 表格中打开、计算并保存。`samples/示例数据.xlsx` 已注入缓存结果并保留原格式，可直接演示；
- WPS 网页版、移动端、Linux/macOS 暂不在本版本范围；
- `.doc`/`DOCVARIABLE` 字段路径已在 WPS 12.1.0.29670 上验收；其他 WPS 版本未逐一验证，建议首次使用时在副本上确认字段插入与更新。
