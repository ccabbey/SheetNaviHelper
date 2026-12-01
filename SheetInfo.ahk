#Requires AutoHotkey v2.0
; 2026-12-01 22:02:03 修改: 改为按活动表名构造快照记录, 输出可见性文本

/**
 * @class - SheetInfo
 * Sheet实体类, 封装Sheet对象引用、表名、可见性、激活状态等信息。
 */
class SheetInfo {

    /** 可见性代码到显示文本的映射 (XlSheetVisibility: -1 可见, 0 隐藏, 2 深度隐藏) */
    static visibilityText := Map(-1, '', 0, '隐藏', 2, '深度隐藏')

    SheetObj := ''
    Name := ''
    Visibility := ''
    /** 可见性的中文显示文本, 可见时为空 */
    VisibilityText := ''
    Active := false

    /**
     * @param {WorkSheet} sh - 工作表对象引用
     * @param {String} activeName - 当前活动工作表名
     */
    __New(sh, activeName) {
        this.SheetObj := sh
        this.Name := sh.Name
        this.Visibility := sh.Visible
        this.VisibilityText := SheetInfo.visibilityText[this.Visibility]
        this.Active := this.Name = activeName
    }
}
