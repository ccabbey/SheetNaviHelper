#Requires AutoHotkey v2.0
; 2026-12-01 22:02:03 修改: 以窗口句柄取 Application, 轮询快照替代 COM 事件

#Include SheetInfo.ahk

/**
 * @class ExcelWatcher
 * 轮询 Excel 前台窗口的工作表快照。
 * 通过 Excel 主窗口句柄取 Application 对象，天然支持多实例/多进程；
 * 仅在快照指纹变化时通知观察者，不依赖容易失效的 COM 事件连接。
 */
class ExcelWatcher {

    /** 轮询间隔(毫秒): 足够快以做到切表后近乎即时同步, 又不产生可感知的 CPU 开销 */
    static PollInterval := 400

    __New() {
        this.Observer := ''
        this.Hwnd := 0
        this.App := ''
        this.AppHwnd := 0
        this.Snapshot := []
        this.WorkbookName := ''
        this.Fingerprint := ''
        this.Busy := false
    }

    /**
     * 开始监视
     * @param observer 需实现 OnSheetsChanged(sheets, workbookName)
     */
    Start(observer) {
        this.Observer := observer
        this.Poll()
        SetTimer(ObjBindMethod(this, 'Poll'), ExcelWatcher.PollInterval)
    }

    Stop() {
        SetTimer(ObjBindMethod(this, 'Poll'), 0)
    }

    /**
     * 读取一次快照
     * @param {Boolean} force - 为 true 时忽略指纹变化，强制通知观察者
     */
    Poll(force := false) {
        if this.Busy
            return
        this.Busy := true
        try {
            hwnd := this.ResolveHwnd()
            if !hwnd {
                if this.Hwnd {
                    this.ResetTracking()
                    this.Notify()
                }
                return
            }
            app := this.GetApp(hwnd)
            try {
                count := app.Workbooks.Count
            } catch {
                return
            }
            if count = 0 {
                if this.Fingerprint != '' {
                    this.Fingerprint := ''
                    this.Snapshot := []
                    this.WorkbookName := ''
                    this.Notify()
                }
                return
            }
            snap := this.ReadSnapshot(app)
            fp := this.MakeFingerprint(hwnd, snap)
            if force or fp != this.Fingerprint {
                this.Hwnd := hwnd
                this.Fingerprint := fp
                this.Snapshot := snap.Sheets
                this.WorkbookName := snap.Name
                this.Notify()
            }
        } catch {
            ; Excel 忙(RPC 被拒绝)或窗口已失效, 下一轮重试
        } finally {
            this.Busy := false
        }
    }

    /** 前台是 Excel 时跟踪它, 否则沿用上次跟踪的窗口 */
    ResolveHwnd() {
        active := WinActive('ahk_class XLMAIN')
        if active
            return active
        if this.Hwnd and WinExist('ahk_id ' this.Hwnd)
            return this.Hwnd
        return WinExist('ahk_class XLMAIN')
    }

    GetApp(hwnd) {
        if this.AppHwnd = hwnd and this.App
            return this.App
        app := this.GetExcelApp(hwnd)
        this.App := app
        this.AppHwnd := hwnd
        return app
    }

    ResetTracking() {
        this.Hwnd := 0
        this.App := ''
        this.AppHwnd := 0
        this.Snapshot := []
        this.WorkbookName := ''
        this.Fingerprint := ''
    }

    /** 读取活动工作簿的工作表信息 */
    ReadSnapshot(app) {
        wb := app.ActiveWorkbook
        activeName := wb.ActiveSheet.Name
        sheets := []
        for sh in wb.Worksheets
            sheets.Push(SheetInfo(sh, activeName))
        return { Name: wb.Name, FullName: wb.FullName, Sheets: sheets }
    }

    /** 指纹包含窗口句柄, 以便同一工作簿在不同 Excel 实例间切换时也能刷新 */
    MakeFingerprint(hwnd, snap) {
        fp := hwnd . Chr(1) . snap.FullName
        for sh in snap.Sheets
            fp .= Chr(1) . (sh.Active ? '*' : '') . sh.Name . Chr(2) . sh.Visibility
        return fp
    }

    Notify() {
        if this.Observer and this.Observer.HasMethod('OnSheetsChanged')
            this.Observer.OnSheetsChanged(this.Snapshot, this.WorkbookName)
    }

    /**
     * 通过 Excel 主窗口句柄取得该进程的 Application 对象(支持多实例)。
     * 部分 Excel 版本的 XLMAIN 不提供 Native OM，需从工作表视图子窗口 EXCEL7
     * 取 Window 对象，再取它的 Application。
     */
    GetExcelApp(hwnd) {
        static iid := 0
        if !iid {
            iid := Buffer(16, 0)
            if DllCall('ole32\CLSIDFromString', 'Str', '{00020400-0000-0000-C000-000000000046}', 'Ptr', iid.Ptr, 'Int') < 0
                throw Error('CLSIDFromString failed')
        }
        ; EXCEL7 位于 XLDESK 之下, 个别版本可能直接挂在 XLMAIN 上
        viewHwnd := DllCall('user32\FindWindowEx', 'Ptr', hwnd, 'Ptr', 0, 'Str', 'EXCEL7', 'Ptr', 0, 'Ptr')
        if !viewHwnd {
            deskHwnd := DllCall('user32\FindWindowEx', 'Ptr', hwnd, 'Ptr', 0, 'Str', 'XLDESK', 'Ptr', 0, 'Ptr')
            if deskHwnd
                viewHwnd := DllCall('user32\FindWindowEx', 'Ptr', deskHwnd, 'Ptr', 0, 'Str', 'EXCEL7', 'Ptr', 0, 'Ptr')
        }
        if !viewHwnd
            throw Error('EXCEL7 window not found')
        pacc := 0
        hr := DllCall('oleacc\AccessibleObjectFromWindow', 'Ptr', viewHwnd, 'UInt', 0xFFFFFFF0, 'Ptr', iid.Ptr, 'Ptr*', &pacc, 'Int')
        if hr < 0 or !pacc
            throw Error('AccessibleObjectFromWindow failed: ' hr)
        return ComValue(9, pacc).Application
    }
}
