namespace WordCraft
{
    public static class RibbonMarkup
    {
        public const string Xml =
            "<customUI xmlns=\"http://schemas.microsoft.com/office/2009/07/customui\">" +
            "  <ribbon>" +
            "    <tabs>" +
            "      <tab id=\"WordCraftTab\" label=\"智排工作台\">" +
            "        <group id=\"WordCraftPanelGroup\" label=\"工作台\">" +
            "          <button id=\"BtnTogglePane\" label=\"打开/隐藏&#10;智排面板\" size=\"large\" imageMso=\"ViewSideBySide\" onAction=\"OnToggleTaskPane\" supertip=\"打开或隐藏右侧智排工作台侧边栏\" />" +
            "        </group>" +
            "        <group id=\"WordCraftQuickGroup\" label=\"高频排版\">" +
            "          <button id=\"BtnAcademicBody\" label=\"论文正文\" size=\"large\" imageMso=\"AlignJustify\" onAction=\"OnQuickAcademicBody\" supertip=\"选中段落设为宋体 + Times New Roman 小四、1.5倍行距、首行缩进2字符\" />" +
            "          <button id=\"BtnThreeLine\" label=\"学术三线表\" size=\"large\" imageMso=\"TableInsert\" onAction=\"OnQuickThreeLineTable\" supertip=\"将当前光标所在表格转换为标准学术三线表\" />" +
            "        </group>" +
            "        <group id=\"WordCraftFinishGroup\" label=\"收尾\">" +
            "          <button id=\"BtnUpdateFields\" label=\"刷新目录/域\" size=\"large\" imageMso=\"Refresh\" onAction=\"OnQuickUpdateFields\" supertip=\"一键刷新全文目录页码及所有域代码\" />" +
            "          <button id=\"BtnExportPdf\" label=\"导出PDF\" size=\"large\" imageMso=\"FileSaveAsPdfOrXps\" onAction=\"OnQuickExportPdf\" supertip=\"直接导出高清 PDF 到当前文档同目录\" />" +
            "        </group>" +
            "      </tab>" +
            "    </tabs>" +
            "  </ribbon>" +
            "</customUI>";
    }
}
