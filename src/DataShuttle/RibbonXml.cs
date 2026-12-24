namespace DataShuttle
{
    internal static class RibbonXml
    {
        // Ribbon callbacks on a classic COM add-in are discovered through IDispatch.
        // Keep this XML deliberately simple: the Ribbon has a button to cycle sheets
        // and the task pane has a full list-based sheet selector. (A dynamic Ribbon
        // dropDown made this Word build reject the entire custom UI at load time.)
        public const string CustomUI =
            "<customUI xmlns=\"http://schemas.microsoft.com/office/2009/07/customui\" onLoad=\"OnRibbonLoad\">" +
              "<ribbon><tabs><tab id=\"DS_Tab\" label=\"数据穿梭\">" +
                "<group id=\"DS_SourceGroup\" label=\"Excel数据源\">" +
                  "<button id=\"DS_ChooseExcel\" label=\"选择Excel\" size=\"large\" onAction=\"OnRibbonAction\" getImage=\"GetRibbonImage\" " +
                    "screentip=\"选择Excel工作簿\" supertip=\"选择Excel工作簿。默认使用第一张工作表，可在任务窗格或“切换Sheet”中切换。\"/>" +
                  "<button id=\"DS_Sheet\" label=\"切换Sheet\" size=\"large\" onAction=\"OnRibbonAction\" getImage=\"GetRibbonImage\" " +
                    "screentip=\"切换到下一张工作表\" supertip=\"在当前Excel工作簿的工作表之间依次切换。也可以在右侧数据窗格的工作表列表中选择。\"/>" +
                "</group>" +
                "<group id=\"DS_DataGroup\" label=\"数据\">" +
                  "<button id=\"DS_ShowData\" label=\"数据窗格\" size=\"large\" onAction=\"OnRibbonAction\" getImage=\"GetRibbonImage\" " +
                    "screentip=\"打开数据窗格\" supertip=\"打开数据窗格。双击名称定位使用位置，双击数值插入到当前光标处。\"/>" +
                  "<button id=\"DS_Update\" label=\"更新数据\" size=\"large\" onAction=\"OnRibbonAction\" getImage=\"GetRibbonImage\" " +
                    "screentip=\"读取Excel并一键更新文档\" supertip=\"读取Excel工作簿的已保存版本，更新文档中所有关联的引用，并在任务窗格中显示更新记录。\"/>" +
                  "<button id=\"DS_ShowHistory\" label=\"更新记录\" size=\"large\" onAction=\"OnRibbonAction\" getImage=\"GetRibbonImage\" " +
                    "screentip=\"查看更新记录\" supertip=\"查看每次更新中哪些数据发生变化，以及变化前后的值。\"/>" +
                "</group>" +
                "<group id=\"DS_DisplayGroup\" label=\"显示\">" +
                  "<button id=\"DS_Highlight\" label=\"突出显示\" size=\"large\" onAction=\"OnRibbonAction\" getImage=\"GetRibbonImage\" " +
                    "screentip=\"突出显示来自Excel的数据\" supertip=\"把插件插入的引用显示为蓝色，手动填写的内容不受影响。固定颜色的数据保持自己的颜色。\"/>" +
                  "<button id=\"DS_Black\" label=\"一键黑色\" size=\"large\" onAction=\"OnRibbonAction\" getImage=\"GetRibbonImage\" " +
                    "screentip=\"将引用恢复为黑色\" supertip=\"把没有设置固定颜色的引用恢复为黑色，同时保留与Excel的关联。\"/>" +
                "</group>" +
                "<group id=\"DS_TableGroup\" label=\"表格处理\">" +
                  "<splitButton id=\"DS_TableStyleSplit\" size=\"large\">" +
                    "<button id=\"DS_TableStyleApply\" label=\"样式调整\" onAction=\"OnRibbonAction\" getImage=\"GetRibbonImage\" " +
                      "screentip=\"调整选中表格的样式\" supertip=\"把选中表格内的段落设为：左右缩进0、特殊格式无、段前段后间距0、单倍行距，并取消“自动调整右缩进”和“对齐到网格”；已配置的表格高度、对齐方式、标题/正文字体和重复标题行会一并应用。\"/>" +
                    "<menu id=\"DS_TableStyleMenu\">" +
                      "<button id=\"DS_TableStyleConfig\" label=\"样式配置\" onAction=\"OnRibbonAction\" getImage=\"GetRibbonImage\" " +
                        "screentip=\"配置表格样式\" supertip=\"设置表格高度、对齐方式、标题/正文字体和重复标题行；未配置的项目在样式调整时保持原样。\"/>" +
                    "</menu>" +
                  "</splitButton>" +
                "</group>" +
                "<group id=\"DS_HelpGroup\" label=\"帮助\">" +
                  "<button id=\"DS_Help\" label=\"使用说明\" size=\"large\" onAction=\"OnRibbonAction\" getImage=\"GetRibbonImage\" " +
                    "screentip=\"查看快速使用说明\" supertip=\"查看数据穿梭的三步操作方法和使用提示。\"/>" +
                "</group>" +
              "</tab></tabs></ribbon>" +
            "</customUI>";
    }
}
