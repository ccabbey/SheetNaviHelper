#Requires AutoHotkey v2.0.18+
; 2026-12-02 23:19:01 修改: 主窗口与迷你图标分别记忆各自位置, 切换时各自回到上次位置; 版本号升至 1.3.0

#Include GuiReSizer.ahk
#Include ExcelWatcher.ahk

#SingleInstance Force

; 程序版本号
APP_VERSION := '1.3.0.261202'

; Excel 工作表可见性常量 (对应 XlSheetVisibility)
XL_SHEET_VISIBLE := -1      ; 工作表可见
XL_SHEET_HIDDEN := 0        ; 工作表隐藏
XL_SHEET_VERY_HIDDEN := 2   ; 工作表深度隐藏

; 过滤下拉框选项序号 (与条目顺序一致)
FILTER_ALL := 1             ; 全部
FILTER_VISIBLE := 2         ; 可见
FILTER_HIDDEN := 3          ; 隐藏
FILTER_VERY_HIDDEN := 4     ; 深度隐藏

; 界面尺寸
UI_FONT := 'S10'            ; 界面统一字号
FILTER_WIDTH := 95          ; 过滤下拉框宽度
LV_BOTTOM_MARGIN := 38      ; 列表底部留白, 用于放置按钮行

; 列表列宽 (对应 LVM_SETCOLUMNWIDTH 的像素值)
COL_NAME_WIDTH := 180       ; 名称列默认宽度
COL_VIS_WIDTH := 80         ; 可见性列默认宽度

; 迷你图标 (主窗口最小化后显示的置顶小窗)
MINI_SIZE := 48             ; 迷你图标窗口边长
MINI_ALPHA := 180           ; 迷你图标窗口透明度 (0-255, 255 为完全不透明)
MINI_ICON := A_ScriptDir '\NaviHelper.ico'  ; 自定义迷你图标文件, 放在脚本同目录自行替换, 不存在时回退 AHK 默认图标

; program entrance
app := Program()
app.Start()

class Program {

    __New() {
        this.sheets := []
        this.view := []
        this.workbookName := ''
        this.watcher := ''
        this.mini := false
        this.mainX := 0  ; 主窗口最小化前的位置, 恢复时回到这里
        this.mainY := 0
        this.miniX := ''  ; 迷你图标上次所在位置, 下一次最小化时回到这里 (空表示尚未记录)
        this.miniY := ''
        this.ui := this.MakeGUI()
        this.miniGui := this.MakeMiniGui()
        ; 迷你图标: 左键按下交给系统拖动, 双击恢复主窗口
        OnMessage(0x0201, (wParam, lParam, msg, hwnd) => this.OnMiniDown(hwnd))
        OnMessage(0x0203, (wParam, lParam, msg, hwnd) => this.OnMiniDblClick(hwnd))
    }

    MakeGUI() {
        ui := Gui('+Resize +AlwaysOnTop'), ui.Opt('+MinSize280x200')

        ui.MarginX := ui.MarginY := 5
        ui.Title := 'NaviHelper'
        ui.SetFont(UI_FONT, 'Arial')
        ui.OnEvent('Size', (gui, minmax, w, h) => this.OnSize(gui, minmax, w, h))

        ui.controls := {}
        sb := ui.controls.searchEdit := ui.AddEdit('w200 r1', '')
        sb.Width := -105
        sb.OnEvent('Change', (*) => this.RefreshView())

        filter := ui.controls.filterDropDown := ui.AddDropDownList('x+5 w' FILTER_WIDTH ' Choose1', this.FilterItems())
        filter.OnEvent('Change', (*) => this.RefreshView())
        filter.X := -(FILTER_WIDTH + 5)

        lv := ui.controls.sheetListView := ui.AddListView('section xs w200 h200 Grid', ['名称', '可见性'])
        lv.ModifyCol(1, COL_NAME_WIDTH)
        lv.ModifyCol(2, COL_VIS_WIDTH)
        lv.Width := -5
        lv.Height := -LV_BOTTOM_MARGIN
        lv.OnEvent('DoubleClick', (*) => this.OnActivate())

        btnShow := ui.controls.btnShow := ui.AddButton('section xs y+5 w60', '可见')
        btnHide := ui.controls.btnHide := ui.AddButton('x+5 w60', '隐藏')
        btnVeryHidden := ui.controls.btnVeryHidden := ui.AddButton('x+5 w80', '深度隐藏')
        for btn in [btnShow, btnHide, btnVeryHidden]
            btn.Y := -30
        btnShow.OnEvent('Click', (*) => this.OnSetVisibility(XL_SHEET_VISIBLE))
        btnHide.OnEvent('Click', (*) => this.OnSetVisibility(XL_SHEET_HIDDEN))
        btnVeryHidden.OnEvent('Click', (*) => this.OnSetVisibility(XL_SHEET_VERY_HIDDEN))

        ; 右下角版本按钮
        aboutBtn := ui.controls.aboutBtn := ui.AddButton('yp w24', '?')
        aboutBtn.X := -30
        aboutBtn.Y := -30
        aboutBtn.OnEvent('Click', (*) => this.ShowVersion())

        ui.OnEvent('Close', (*) => ExitApp())
        return ui
    }

    /** 迷你图标窗口: 无标题栏, 置顶, 半透明, 不在任务栏显示 */
    MakeMiniGui() {
        mini := Gui('-Caption -Border +AlwaysOnTop +ToolWindow')
        ; Gui 默认边距为字高的 1.25 倍, 会把 MINI_SIZE 大小的图片挤偏并裁切, 必须清零
        mini.MarginX := mini.MarginY := 0
        icon := FileExist(MINI_ICON) ? MINI_ICON : A_AhkPath
        this.miniPic := mini.AddPicture('w' MINI_SIZE ' h' MINI_SIZE ' +0x200', icon)  ; +0x200 = SS_CENTERIMAGE, 图标居中显示
        WinSetTransparent(MINI_ALPHA, mini)
        return mini
    }

    /** 窗口尺寸事件: 最小化时改显示迷你图标, 其余情况交给 GuiReSizer */
    OnSize(gui, minmax, w, h) {
        if minmax = -1 {
            WinRestore(gui)  ; 取消系统最小化, 否则取不到原窗口位置
            this.EnterMini()
            return
        }
        GuiReSizer(gui, minmax, w, h)
    }

    /** 进入迷你模式: 记住主窗口位置, 图标回到它上次的位置 (首次为窗口位置) */
    EnterMini() {
        if this.mini
            return
        this.ui.GetPos(&x, &y)
        this.mainX := x
        this.mainY := y
        if this.miniX = '' {
            this.miniX := x
            this.miniY := y
        }
        this.mini := true
        WinHide(this.ui)
        this.miniGui.Show('x' this.miniX ' y' this.miniY ' w' MINI_SIZE ' h' MINI_SIZE ' NoActivate')
    }

    /** 迷你图标上左键按下: 借 WM_NCLBUTTONDOWN(HTCAPTION) 交给系统拖动 */
    OnMiniDown(hwnd) {
        if !this.mini
            return
        if hwnd = this.miniGui.Hwnd or hwnd = this.miniPic.Hwnd
            PostMessage(0xA1, 2, 0, , this.miniGui)  ; 0xA1 = WM_NCLBUTTONDOWN, 2 = HTCAPTION
    }

    /** 迷你图标上双击: 恢复主窗口 */
    OnMiniDblClick(hwnd) {
        if !this.mini
            return
        if hwnd = this.miniGui.Hwnd or hwnd = this.miniPic.Hwnd
            this.RestoreMain()
    }

    /** 恢复主窗口: 回到最小化前的位置, 同时记住图标当前位置 */
    RestoreMain() {
        if !this.mini
            return
        this.miniGui.GetPos(&x, &y)
        this.miniX := x
        this.miniY := y
        this.mini := false
        this.miniGui.Hide()
        this.ui.Show('x' this.mainX ' y' this.mainY)
        GuiReSizer.Now(this.ui)
    }

    Start() {
        this.ui.Show('AutoSize')
        this.watcher := ExcelWatcher()
        this.watcher.Start(this)
        HotIfWinActive('ahk_id ' this.ui.Hwnd)
        Hotkey('Tab', (*) => this.ui.controls.searchEdit.Focus())
        HotIf()
    }

    /** 观察者回调: Excel 工作表快照发生变化 */
    OnSheetsChanged(sheets, workbookName) {
        this.sheets := sheets
        this.workbookName := workbookName
        this.ui.Title := workbookName != '' ? workbookName : 'NaviHelper'
        this.UpdateFilterItems()
        this.RefreshView()
    }

    /** 过滤下拉框条目: 每种状态附带工作表总数 */
    FilterItems() {
        total := this.sheets.Length
        visible := hidden := veryHidden := 0
        for sh in this.sheets {
            if sh.Visibility = XL_SHEET_VISIBLE
                visible++
            else if sh.Visibility = XL_SHEET_HIDDEN
                hidden++
            else if sh.Visibility = XL_SHEET_VERY_HIDDEN
                veryHidden++
        }
        return [
            '全部(' total ')',
            '可见(' visible ')',
            '隐藏(' hidden ')',
            '深度(' veryHidden ')'
        ]
    }

    /** 重建过滤下拉框条目, 并保持当前选择 */
    UpdateFilterItems() {
        ddl := this.ui.controls.filterDropDown
        index := ddl.Value
        ddl.Delete()
        ddl.Add(this.FilterItems())
        ddl.Value := index
    }

    /** 按搜索词和可见性筛选结果重建列表, 尽量保留原选中行 */
    RefreshView() {
        lv := this.ui.controls.sheetListView
        keepName := ''
        selRow := lv.GetNext(0)
        if selRow and selRow <= this.view.Length
            keepName := this.view[selRow].Name

        keyword := this.ui.controls.searchEdit.Text
        mode := this.ui.controls.filterDropDown.Value
        view := []
        for sh in this.sheets {
            if keyword != '' and !InStr(sh.Name, keyword)
                continue
            if mode = FILTER_VISIBLE and sh.Visibility != XL_SHEET_VISIBLE
                continue
            if mode = FILTER_HIDDEN and sh.Visibility != XL_SHEET_HIDDEN
                continue
            if mode = FILTER_VERY_HIDDEN and sh.Visibility != XL_SHEET_VERY_HIDDEN
                continue
            view.Push(sh)
        }
        this.view := view

        lv.Delete()
        activeRow := keepRow := 0
        for i, sh in view {
            lv.Add('', sh.Name, sh.VisibilityText)
            if sh.Active
                activeRow := i
            if keepName != '' and sh.Name = keepName
                keepRow := i
        }
        row := keepRow ? keepRow : activeRow
        if row
            lv.Modify(row, 'Select Focus Vis')
    }

    /** 双击跳转到对应工作表 */
    OnActivate() {
        lv := this.ui.controls.sheetListView
        row := lv.GetNext(0, 'Focused')
        if !row or row > this.view.Length
            return
        try
            this.view[row].SheetObj.Activate
        catch Error as e
            MsgBox '激活工作表失败: ' e.Message, 'NaviHelper', 'Icon!'
        this.watcher.Poll(true)
    }

    /** 按钮: 对选中行设置可见性 */
    OnSetVisibility(visibility) {
        lv := this.ui.controls.sheetListView
        row := lv.GetNext(0)
        if !row or row > this.view.Length
            return
        this.SetSheetVisibility(this.view[row], visibility)
    }

    /** 显示版本信息 */
    ShowVersion() {
        ; 主窗口置顶会让弹窗藏到下层, 弹出期间临时取消置顶
        this.ui.Opt('-AlwaysOnTop')
        text := 'NaviHelper v' APP_VERSION '`n`n用法:`n· 输入关键字筛选工作表`n· 下拉框按可见性过滤(含数量统计)`n· 双击列表项切换激活工作表`n· 列表下方按钮设置选中工作表可见性`n· Tab 键定位搜索框`n`nAuthor: ali`nAI-assisted: DeepSeek-V4.1-Flash'
        MsgBox text, '版本信息', 'Iconi'
        this.ui.Opt('+AlwaysOnTop')
    }

    /** 修改工作表可见性, 失败时提示 */
    SetSheetVisibility(sh, visibility) {
        if !IsObject(sh)
            return
        try
            sh.SheetObj.Visible := visibility
        catch Error as e {
            MsgBox '设置可见性失败: ' e.Message, 'NaviHelper', 'Icon!'
            return
        }
        this.watcher.Poll(true)
    }
}
