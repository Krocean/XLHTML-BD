' XLHTML-BD: live HTML on an Excel sheet, for Excel on Windows and Excel for Mac.
' Built on the ideas and the WebView2 host of PPHTML-BD (https://github.com/Krocean/PPHTML-BD, MIT License).
' The shell call on a Mac (popen in libc) is the technique of VBA-Web (https://github.com/VBA-tools/VBA-Web, MIT).

Option Explicit

' ---------------------------------------------------------------------------
'  What is in the workbook
'
'  - On a sheet: a picture (or a group) named htmlArea1, htmlArea2, ... It is the still picture of page 1, 2, ...
'    and it is what a PC without macros, Excel on the web and a phone show.
'  - A very hidden sheet "xlhtml_data": every page with its files, as base64 text in cells (any Excel can read
'    cells; nothing else is needed to carry the files).
'       row 1:  "xl-html" | format | number of pages | document id | options ("pic=keep": the pictures stay as built)
'       page :  "page" | n | title | cw=..;ch=..;bg=#rrggbb;kind=bundle|url;hash=.. | entry file or address
'       file :  "file" | n | relative path | bytes | chunks | chunk 1 | chunk 2 | ...
'       snap :  "snap" | n | the cells page n uses, each as "<how>|<cells>" ("v|Sheet1!B2" the value, "t|B7" the
'               text as shown, "bmrf|Sales" a whole list with both, where its rows are, only the rows a filter shows)
'       row 2:  "asset" | "bridge" | the script that gives a page its "xl" object (the cells), in chunks
'
'  What this code does
'
'  - Windows: the page runs on the sheet. A browser view (Edge WebView2) sits exactly over the picture and
'    follows it when the sheet is scrolled, zoomed or resized. The page and the cells are linked both ways: the
'    page reads and watches cells (a changed cell reaches it at once) and what the page writes lands in the
'    cells. A page can follow a whole list or table (also what a filter shows of it), add rows to it, hear
'    which cells are selected and let Excel find a value (goal seek). When the workbook is saved or printed,
'    the still picture becomes what the page shows then. Without WebView2 a click on the picture opens the
'    page in the PC's browser.
'  - Mac: Excel for Mac has no browser view for VBA. A click on the picture writes the page's files to a
'    temporary folder and opens the page in the Mac's browser, with the values the cells have; while the
'    workbook is open, changed cells are passed on to that page. Nothing comes back from the browser.
'  This code changes cells only when a page on the sheet asks for it (window.xl); never anything else.
' ---------------------------------------------------------------------------

Public Const XH_VERSION As String = "0.2.0"
Private Const XH_SHEET As String = "xlhtml_data"
Private Const XH_AREA As String = "htmlarea"
Private Const XH_FIRST_ROW As Long = 3
Private Const XH_MARK As String = "xlhtml.ok"

Private Const MSG_PAUSE As String = "HTML {C77C}{C2DC} {C815}{C9C0} {C911} - Ctrl+Shift+H {B97C} {B204}{B974}{BA74} {B2E4}{C2DC} {C2E4}{D589}{B429}{B2C8}{B2E4}"
Private Const MSG_OPENFAIL As String = "HTML {C744} {C5F4}{C9C0} {BABB}{D588}{C2B5}{B2C8}{B2E4}. {C544}{B798} {D30C}{C77C}{C744} {BE0C}{B77C}{C6B0}{C800}{B85C} {C9C1}{C811} {C5F4}{C5B4} {C8FC}{C138}{C694}:"
Private Const MSG_NODATA As String = "{C774} {D1B5}{D569} {BB38}{C11C}{C5D0}{B294} HTML {C774} {B4E4}{C5B4} {C788}{C9C0} {C54A}{C2B5}{B2C8}{B2E4}."

' ---- the pages (both systems)
Private mLoaded As Boolean, mCount As Long, mDocId As String
Private mHas() As Boolean, mTitle() As String, mCw() As Long, mCh() As Long, mBg() As Long
Private mEntry() As String, mKind() As String, mHash() As String, mFolder() As String
Private mDec(0 To 255) As Long, mDecReady As Boolean
Private mLog As String
Private mRoot As String
Private mEvents As clsXlEvents
' ---- the cells and the pages (both systems)
Private mRS As String, mUS As String    ' separators of rows and of cells in the values that travel to a page
Private mGS As String                   ' separator of the values and the texts when a page asks for both
Private mVisSig As String               ' which rows the last reading found shown (a filter hides rows)
Private mOptions As String              ' options of the workbook (row 1 of the data sheet)
Private mPgSheet() As String            ' the sheet the picture of each page is on (looked up when needed)
Private mBuf() As Byte, mBufN As Long
' the pages that were opened in a browser: their cell values are written again when cells change
Private mSnapOn() As Boolean, mSnapSig() As String, mSnapAny As Boolean, mSnapAt As Single, mSnapStale As Boolean

#If Mac Then

Private Declare PtrSafe Function xh_popen Lib "/usr/lib/libc.dylib" Alias "popen" (ByVal command As String, ByVal mode As String) As LongPtr
Private Declare PtrSafe Function xh_pclose Lib "/usr/lib/libc.dylib" Alias "pclose" (ByVal stream As LongPtr) As Long

#Else

Public Type RECT_T
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type

Public Type POINT_T
    x As Long
    y As Long
End Type

Public Type LASTINPUT_T
    cbSize As Long
    dwTime As Long
End Type

Public Type GUID_T
    d1 As Long
    d2 As Integer
    d3 As Integer
    d4(0 To 7) As Byte
End Type

Public Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal ms As Long)
Private Declare PtrSafe Function FindWindowExW Lib "user32" (ByVal hParent As LongPtr, ByVal hAfter As LongPtr, ByVal lpClassName As LongPtr, ByVal lpWindowName As LongPtr) As LongPtr
Private Declare PtrSafe Function IsWindow Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare PtrSafe Function IsWindowVisible Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare PtrSafe Function GetClientRect Lib "user32" (ByVal hWnd As LongPtr, ByRef rc As RECT_T) As Long
Private Declare PtrSafe Function GetWindowRect Lib "user32" (ByVal hWnd As LongPtr, ByRef rc As RECT_T) As Long
Private Declare PtrSafe Function ScreenToClient Lib "user32" (ByVal hWnd As LongPtr, ByRef pt As POINT_T) As Long
Private Declare PtrSafe Function SetWindowPos Lib "user32" (ByVal hWnd As LongPtr, ByVal hAfter As LongPtr, ByVal x As Long, ByVal y As Long, ByVal cx As Long, ByVal cy As Long, ByVal uFlags As Long) As Long
Private Declare PtrSafe Function ShowWindow Lib "user32" (ByVal hWnd As LongPtr, ByVal nCmdShow As Long) As Long
Private Declare PtrSafe Function CreateWindowExW Lib "user32" (ByVal dwExStyle As Long, ByVal lpClassName As LongPtr, ByVal lpWindowName As LongPtr, ByVal dwStyle As Long, ByVal x As Long, ByVal y As Long, ByVal nWidth As Long, ByVal nHeight As Long, ByVal hWndParent As LongPtr, ByVal hMenu As LongPtr, ByVal hInstance As LongPtr, ByVal lpParam As LongPtr) As LongPtr
Private Declare PtrSafe Function DestroyWindow Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare PtrSafe Function GetWindowTextW Lib "user32" (ByVal hWnd As LongPtr, ByVal lpString As LongPtr, ByVal cch As Long) As Long
Private Declare PtrSafe Function GetDpiForWindow Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare PtrSafe Function SetThreadDpiAwarenessContext Lib "user32" (ByVal ctx As LongPtr) As LongPtr
Private Declare PtrSafe Function GetWindowDpiAwarenessContext Lib "user32" (ByVal hWnd As LongPtr) As LongPtr
Private Declare PtrSafe Function SetTimer Lib "user32" (ByVal hWnd As LongPtr, ByVal nIDEvent As LongPtr, ByVal uElapse As Long, ByVal lpTimerFunc As LongPtr) As LongPtr
Private Declare PtrSafe Function KillTimer Lib "user32" (ByVal hWnd As LongPtr, ByVal nIDEvent As LongPtr) As Long
Private Declare PtrSafe Function CreateFileW Lib "kernel32" (ByVal lpFileName As LongPtr, ByVal dwDesiredAccess As Long, ByVal dwShareMode As Long, ByVal lpSecurityAttributes As LongPtr, ByVal dwCreationDisposition As Long, ByVal dwFlagsAndAttributes As Long, ByVal hTemplateFile As LongPtr) As LongPtr
Private Declare PtrSafe Function WriteFile Lib "kernel32" (ByVal hFile As LongPtr, ByVal lpBuffer As LongPtr, ByVal nNumberOfBytesToWrite As Long, ByRef lpNumberOfBytesWritten As Long, ByVal lpOverlapped As LongPtr) As Long
Private Declare PtrSafe Function CloseHandle Lib "kernel32" (ByVal hObject As LongPtr) As Long
Private Declare PtrSafe Function CreateDirectoryW Lib "kernel32" (ByVal lpPathName As LongPtr, ByVal lpSecurityAttributes As LongPtr) As Long
Private Declare PtrSafe Function GetFileAttributesW Lib "kernel32" (ByVal lpFileName As LongPtr) As Long
Private Declare PtrSafe Function DeleteFileW Lib "kernel32" (ByVal lpFileName As LongPtr) As Long
Private Declare PtrSafe Function GetEnvironmentVariableW Lib "kernel32" (ByVal lpName As LongPtr, ByVal lpBuffer As LongPtr, ByVal nSize As Long) As Long
Private Declare PtrSafe Function ShellExecuteW Lib "shell32" (ByVal hWnd As LongPtr, ByVal lpOperation As LongPtr, ByVal lpFile As LongPtr, ByVal lpParameters As LongPtr, ByVal lpDirectory As LongPtr, ByVal nShowCmd As Long) As LongPtr
Private Declare PtrSafe Function UrlCreateFromPathW Lib "shlwapi" (ByVal pszPath As LongPtr, ByVal pszUrl As LongPtr, ByRef pcchUrl As Long, ByVal dwFlags As Long) As Long
Private Declare PtrSafe Function GetForegroundWindow Lib "user32" () As LongPtr
Private Declare PtrSafe Function QueryPerformanceCounter Lib "kernel32" (ByRef c As Currency) As Long
Private Declare PtrSafe Function QueryPerformanceFrequency Lib "kernel32" (ByRef c As Currency) As Long
Private Declare PtrSafe Function GetLastInputInfo Lib "user32" (ByRef li As LASTINPUT_T) As Long
Private Declare PtrSafe Function GetTickCount Lib "kernel32" () As Long

Private Const XH_TOKEN As String = "XlHtmlHost_5E21"
Private Const XH_HOST_TLD As String = ".xlhtml.example"

' the script every page gets before its own scripts: says when the page has loaded, passes script errors on
Private Const READY_JS1 As String = "(function(){if(window.top!==window)return;var d=0,s=function(c,a){try{window.chrome.webview.postMessage(c+""\n""+(a||""""))}catch(e){}};var r=function(){if(d)return;d=1;s(""ready"",String(window.innerWidth))};var k=function(){setTimeout(r,2500)};"
Private Const READY_JS2 As String = "if(document.readyState===""complete""){r()}else{window.addEventListener(""load"",r);if(document.readyState===""loading""){document.addEventListener(""DOMContentLoaded"",k)}else{k()}}"
Private Const READY_JS3 As String = "window.addEventListener(""error"",function(e){s(""err"",(e&&e.message?e.message:""error"")+"" @""+(e&&e.filename?e.filename:"""")+"":""+(e&&e.lineno?e.lineno:0))});window.addEventListener(""unhandledrejection"",function(e){s(""err"",""promise: ""+(e&&e.reason&&e.reason.message?e.reason.message:String(e&&e.reason)))});})();"

' ---- the views (Windows)
Private mUp As Boolean                  ' the engine runs and the arrays below exist
Private mPaused As Boolean              ' the user switched the live pages off (Ctrl+Shift+H)
Private mEngineBad As Boolean           ' WebView2 cannot be used on this PC
Private mBusy As Boolean, mStopAsked As Boolean, mResume As Boolean, mKeySet As Boolean
Private mHost As LongPtr                ' the sheet window (EXCEL7) the boxes are children of
Private mTop As LongPtr                 ' the window of the workbook on the desktop
Private mBox() As LongPtr               ' container window of each page
Private mState() As Long                ' 0 not started, 1 loading, 2 loaded, -1 cannot be shown
Private mShown() As Boolean, mWarm() As Boolean, mWarmAt() As Single, mSince() As Single
Private mFx() As Long, mFy() As Long, mFw() As Long, mFh() As Long      ' the whole page, in pixels of the host
Private mVx() As Long, mVy() As Long, mVw() As Long, mVh() As Long      ' the part of it the sheet shows
Private mZoomF() As Double
Private mErr() As String
Private mAreaN As Long, mAreaPage() As Long, mAreaName() As String, mAreaSheet As String, mScanAt As Single
' what the last full look left for the quick looks of the timer: the picture and the pane of every page, the
' window, the size of the sheet window
Private mAreaShp() As Shape, mAreaPane() As Pane, mFastWin As Window, mFastRc As RECT_T
Private mFastOk As Boolean, mFastAt As Double
Private mTick As LongPtr, mTickMs As Long, mMoved As Boolean, mMovedAt As Single
Private mTicks As Long
' ---- the cells and the pages (Windows): what the pages watch
Private mBridgeJs As String, mBridgeRead As Boolean
' a watch: page, the number the page gave it, the cells, how they are read ("v" values, "t" texts as shown,
' "b" both; "r" the whole list around them, "f" only the rows a filter shows, "m" with where the cells are),
' what the page got last (values, texts), which rows were shown then, how many cells it is
Private mWN As Long, mWPage() As Long, mWId() As String, mWAddr() As String, mWMode() As String
Private mWSig() As String, mWTxt() As String, mWVis() As String, mWFilt() As Boolean, mWCells() As Long
' where the cells of a watch are - their sheet, the rows and columns they span (a watch of a whole list also
' counts the cells right around it: a row added below belongs to the list) -, whether they may hold formulas,
' and whether they changed since the page last got them. An event of Excel marks the watches it can mean
' (MarkWatches); only those are read again.
Private mWSh() As String, mWR1() As Long, mWC1() As Long, mWR2() As Long, mWC2() As Long
Private mWForm() As Boolean, mWDirty() As Boolean
' the cells themselves as they were found the last time, their full address then, and whether they are one
' cell that is read the short way
Private mWRng() As Range, mWWhere() As String, mWOne() As Boolean, mWPlain() As Boolean, mPollNo As Long
' a watch that follows a filter: the values and the texts of every row of its list, also of the hidden ones
Private mWAllV() As String, mWAllT() As String
Private mFiltN As Long                 ' how many watches follow a filter (those are looked at more often)
Private mDirty As Boolean               ' cells changed and a page that is shown has not heard of it yet
Private mPgDirty() As Boolean           ' ... which pages
Private mPushing As Boolean, mInWrite As Boolean, mRetry As Boolean
Private mCalcPush As Boolean            ' the last passing-on was that of a calculation (XhChanged)
Private mPollAt As Double, mFiltAt As Double, mPushAt As Double, mPushCost As Double
' the look now and then at all watches, when it takes more than one beat of the timer: where it goes on, that
' it is not through yet, and whether this round reads the large watches too
Private mPollNext As Long, mPollMore As Boolean, mPollBig As Boolean
' large watches (more than XH_BIG cells) are read when the person pauses: since when one waits, when all of
' them were last looked at, what the last look at the filters cost
Private Const XH_BIG As Long = 2000
' the look now and then holds Excel this many milliseconds at a time, at most (the rest: the next beat)
Private Const XH_SLICE As Double = 4#
Private mHeldAt As Double, mBigPollAt As Double, mBigAt As Double, mBigCost As Double
Private mFiltCost As Double, mFiltSpent As Double
Private mFakeOn As Boolean, mFakeAgo As Double  ' for tests: the answer of InputAgo
Private mReads As Double, mReadCells As Double  ' how often watches were read, and how many cells that was
Private mSets As Long
Private mSelOn() As Boolean, mSelN As Long      ' the pages that want to hear which cells are selected
' the still pictures: a page whose cells changed is drawn again (into a file, a little later); when the
' workbook is saved or printed, the picture on the sheet becomes that drawing
Private mPicDirty() As Boolean, mPicAt() As Double, mPicFile() As String, mPicNew() As Boolean
Private mPicBusy As Long, mPicBusyAt As Double, mPicSets As Long
' how long the work takes, in milliseconds (0 a beat of the timer, 1 passing cells on, 2 a write of a page)
Private mPfFreq As Currency, mPfT0 As Currency
Private mPfN(0 To 2) As Long, mPfSum(0 To 2) As Double, mPfMax(0 To 2) As Double

#End If

' =========================================================================== entry points (both systems)

Public Sub Auto_Open()
    XlHtml_Start
End Sub

Public Sub Auto_Close()
    XlHtml_Stop
End Sub

Public Sub XlHtml_Start()
#If Mac Then
#Else
    On Error Resume Next
    If Not LoadData() Then Exit Sub
    If mEvents Is Nothing Then
        Set mEvents = New clsXlEvents
        Set mEvents.App = Application
    End If
    CleanCache
    XhSync "start"
#End If
End Sub

Public Sub XlHtml_Stop()
#If Mac Then
#Else
    On Error Resume Next
    If mBusy Then
        mStopAsked = True
    Else
        XhDown
    End If
#End If
End Sub

' The macro of the pictures. Windows: starts the live page (or opens the browser when this PC has no engine).
' Mac: opens the page in the browser.
Public Sub XlHtml_Click()
    Dim n As Long
    On Error Resume Next
    n = PageOfShape(CStr(Application.Caller))
    Err.Clear
    If Not LoadData() Then
        MsgBox U(MSG_NODATA), vbInformation, "xl-html"
        Exit Sub
    End If
    If n < 1 Or n > mCount Then n = FirstPage()
#If Mac Then
    OpenInBrowser n
#Else
    If mPaused Then
        mPaused = False
        Application.StatusBar = False
    End If
    XhSync "click"
    If mEngineBad Then
        OpenInBrowser n
    ElseIf mUp Then
        If mState(n) < 0 Then OpenInBrowser n
    End If
#End If
End Sub

' Opens the first page (or the page of the selected picture) in the browser of this computer.
Public Sub XlHtml_OpenInBrowser()
    Dim n As Long
    On Error Resume Next
    n = PageOfShape(CStr(Selection.Name))
    Err.Clear
    If Not LoadData() Then
        MsgBox U(MSG_NODATA), vbInformation, "xl-html"
        Exit Sub
    End If
    If n < 1 Or n > mCount Then n = FirstPage()
    OpenInBrowser n
End Sub

' Windows: switches the live pages off (the pictures can be moved and resized) and on again.
Public Sub XlHtml_Toggle()
#If Mac Then
#Else
    On Error Resume Next
    mPaused = Not mPaused
    If mPaused Then
        HideAll
        StopTick
        Application.StatusBar = U(MSG_PAUSE)
    Else
        Application.StatusBar = False
        XhSync "resume"
    End If
#End If
End Sub

Public Function XlHtml_Version() As String
    XlHtml_Version = XH_VERSION
End Function

' Events of the application arrive here (clsXlEvents).
Public Sub XhEvent(ByVal why As String)
    On Error Resume Next
    If mSnapStale Then SnapRefresh True
#If Mac Then
#Else
    If mPaused Then Exit Sub
    If why = "select" Then
        If Not mResume Then Exit Sub
    End If
    XhSync why
#End If
End Sub

' Cells of a sheet changed (target), or a sheet was calculated (no target) (clsXlEvents). The pages on the
' sheet that watch those cells hear of it right away (when many changes follow each other closely - a macro at
' work - not each one is passed on by itself: the timer brings the rest); for the pages opened in a browser
' the values are written again.
Public Sub XhChanged(ByVal sh As Object, ByVal target As Range)
    On Error Resume Next
    If mSnapAny Then SnapRefresh False
#If Mac Then
#Else
    Dim gap As Double, calc As Boolean, some As Boolean, atOnce As Boolean
    If mWN = 0 Or Not mUp Then Exit Sub
    calc = (target Is Nothing)
    some = MarkWatches(sh, target)
    ' nothing a page watches is among these cells: nothing to do
    If calc Then
        If Not some Then Exit Sub
    ElseIf Not mDirty Then
        Exit Sub
    End If
    ' a page that writes cells passes the result on itself, once, when it is done
    If mInWrite Or mPushing Or mBusy Then Exit Sub
    gap = mPushCost * 5#
    If gap < 30# Then gap = 30#
    If gap > 150# Then gap = 150#
    atOnce = (NowMs() - mPushAt >= gap)
    ' Excel tells of a typed value in two steps: first that sheets were calculated, then which cell changed.
    ' The second step belongs to the first and does not wait; the large watches are read in the second only
    ' (once, not twice).
    If Not atOnce And Not calc Then atOnce = mCalcPush
    If atOnce Then PushWatches 0, calc
    If mDirty Then
        ' the timer brings the rest, soon
        mMoved = True
        mMovedAt = Timer
    End If
#End If
End Sub

' Other cells are selected (clsXlEvents): the pages that asked for it hear which.
Public Sub XhSelect(ByVal sh As Object, ByVal target As Range)
#If Mac Then
#Else
    Dim n As Long
    On Error Resume Next
    If mSelN = 0 Or Not mUp Then Exit Sub
    If Not sh.Parent Is ThisWorkbook Then Exit Sub
    For n = 1 To mCount
        If mSelOn(n) Then
            If mShown(n) Then SendSel n, sh, target
        End If
    Next n
#End If
End Sub

' The workbook is about to be saved or printed (clsXlEvents): the still pictures become what the pages show.
Public Sub XhBeforeSave()
#If Mac Then
#Else
    On Error Resume Next
    ' a workbook that saves itself all the time (AutoSave) is left alone here; its pictures follow at printing
    ' and closing
    If AutoSaves() Then Exit Sub
    PicApply
#End If
End Sub

Public Sub XhBeforePrint()
#If Mac Then
#Else
    Dim was As Boolean
    On Error Resume Next
    was = ThisWorkbook.Saved
    If PicApply() > 0 Then
        ' printing alone does not make a workbook one that has to be saved
        If was Then ThisWorkbook.Saved = True
    End If
#End If
End Sub

Public Sub XhClosing(Optional ByVal unused As Long)
#If Mac Then
#Else
    On Error Resume Next
    ' The user may still cancel the closing: the next selection change brings the pages back.
    mResume = True
    ' a workbook with changes that are not saved yet: Excel asks about saving next, and the file should carry
    ' the pictures of now
    If Not ThisWorkbook.Saved Then PicApply
    If mBusy Then
        mStopAsked = True
    Else
        XhDown
    End If
#End If
End Sub

' =========================================================================== the pages (both systems)

Private Function Sep() As String
    Sep = Application.PathSeparator
End Function


Public Sub LogIt(ByVal s As String)
    On Error Resume Next
    mLog = mLog & Format$(Now, "hh:nn:ss") & " " & s & vbLf
    If Len(mLog) > 12000 Then mLog = Mid$(mLog, 4000)
End Sub

' Text in which {XXXX} stands for the character with that code (the source of this project is plain ASCII).
Private Function U(ByVal s As String) As String
    Dim i As Long, r As String, c As String
    On Error Resume Next
    i = 1
    Do While i <= Len(s)
        c = Mid$(s, i, 1)
        If c = "{" And Mid$(s, i + 5, 1) = "}" Then
            r = r & ChrW$(CLng("&H" & Mid$(s, i + 1, 4)))
            i = i + 6
        Else
            r = r & c
            i = i + 1
        End If
    Loop
    U = r
End Function

Private Function DataSheet() As Worksheet
    On Error Resume Next
    Set DataSheet = ThisWorkbook.Worksheets(XH_SHEET)
End Function

Private Function MetaOf(ByVal meta As String, ByVal key As String) As String
    Dim parts() As String, i As Long, k As Long
    On Error Resume Next
    parts = Split(meta, ";")
    For i = LBound(parts) To UBound(parts)
        k = InStr(1, parts(i), "=", vbBinaryCompare)
        If k > 0 Then
            If Trim$(Left$(parts(i), k - 1)) = key Then
                MetaOf = Trim$(Mid$(parts(i), k + 1))
                Exit Function
            End If
        End If
    Next i
End Function

' "#rrggbb" as a colour value of VBA (white when it cannot be read).
Private Function HexColor(ByVal s As String) As Long
    On Error GoTo Fail
    If Left$(s, 1) = "#" Then s = Mid$(s, 2)
    If Len(s) <> 6 Then GoTo Fail
    HexColor = RGB(CLng("&H" & Mid$(s, 1, 2)), CLng("&H" & Mid$(s, 3, 2)), CLng("&H" & Mid$(s, 5, 2)))
    Exit Function
Fail:
    HexColor = RGB(255, 255, 255)
End Function

' Reads the list of pages (once). False when the workbook holds no page.
Private Function LoadData() As Boolean
    Dim ws As Worksheet, last As Long, v As Variant, r As Long, n As Long, mx As Long, meta As String
    If mLoaded Then
        LoadData = (mCount > 0)
        Exit Function
    End If
    On Error GoTo Fail
    mRS = ChrW$(30)
    mUS = ChrW$(31)
    mGS = ChrW$(29)
    mCount = 0
    Set ws = DataSheet()
    If ws Is Nothing Then GoTo Fail
    If CStr(ws.Cells(1, 1).Value) <> "xl-html" Then GoTo Fail
    mDocId = CStr(ws.Cells(1, 4).Value)
    mOptions = LCase$(CStr(ws.Cells(1, 5).Value))
    last = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If last < XH_FIRST_ROW Then GoTo Fail
    v = ws.Range(ws.Cells(1, 1), ws.Cells(last, 5)).Value
    For r = XH_FIRST_ROW To last
        If CStr(v(r, 1)) = "page" Then
            n = CLng(Val(CStr(v(r, 2))))
            If n > mx Then mx = n
        End If
    Next r
    If mx < 1 Or mx > 500 Then GoTo Fail
    ReDim mHas(1 To mx)
    ReDim mTitle(1 To mx)
    ReDim mCw(1 To mx)
    ReDim mCh(1 To mx)
    ReDim mBg(1 To mx)
    ReDim mEntry(1 To mx)
    ReDim mKind(1 To mx)
    ReDim mHash(1 To mx)
    ReDim mFolder(1 To mx)
    ReDim mPgSheet(1 To mx)
    ReDim mSnapOn(1 To mx)
    ReDim mSnapSig(1 To mx)
#If Mac Then
#Else
    ReDim mPgDirty(1 To mx)
    ReDim mSelOn(1 To mx)
    ReDim mPicDirty(1 To mx)
    ReDim mPicAt(1 To mx)
    ReDim mPicFile(1 To mx)
    ReDim mPicNew(1 To mx)
#End If
    For r = XH_FIRST_ROW To last
        If CStr(v(r, 1)) = "page" Then
            n = CLng(Val(CStr(v(r, 2))))
            If n >= 1 And n <= mx Then
                meta = CStr(v(r, 4))
                mHas(n) = True
                mTitle(n) = CStr(v(r, 3))
                mEntry(n) = CStr(v(r, 5))
                mCw(n) = CLng(Val(MetaOf(meta, "cw")))
                mCh(n) = CLng(Val(MetaOf(meta, "ch")))
                mBg(n) = HexColor(MetaOf(meta, "bg"))
                mKind(n) = LCase$(MetaOf(meta, "kind"))
                mHash(n) = MetaOf(meta, "hash")
                If Len(mHash(n)) = 0 Then mHash(n) = "p" & n & "_" & mDocId
            End If
        End If
    Next r
    mCount = mx
    mLoaded = True
    LoadData = True
    Exit Function
Fail:
    mLoaded = True
    mCount = 0
End Function

Private Function FirstPage() As Long
    Dim i As Long
    For i = 1 To mCount
        If mHas(i) Then
            FirstPage = i
            Exit Function
        End If
    Next i
    FirstPage = 1
End Function

' Number of the page a shape name stands for ("htmlArea3" -> 3); 0 when it is not such a name.
Private Function AreaPage(ByVal nm As String) As Long
    On Error Resume Next
    If LCase$(Left$(nm, Len(XH_AREA))) = XH_AREA Then AreaPage = CLng(Val(Mid$(nm, Len(XH_AREA) + 1)))
End Function

' Page of the shape that was clicked. The picture of a page is a group (picture + label): depending on the
' Excel, the name that arrives is the group's or that of the part inside it.
Private Function PageOfShape(ByVal nm As String) As Long
    Dim shp As Shape, it As Shape
    PageOfShape = AreaPage(nm)
    If PageOfShape > 0 Or Len(nm) = 0 Then Exit Function
    On Error Resume Next
    For Each shp In ActiveSheet.Shapes
        If AreaPage(shp.Name) > 0 Then
            ' 6 = a group
            If shp.Type = 6 Then
                For Each it In shp.GroupItems
                    If it.Name = nm Then
                        PageOfShape = AreaPage(shp.Name)
                        Exit Function
                    End If
                Next it
            End If
        End If
    Next shp
End Function

' ---- base64 (plain VBA, the same on both systems)

Private Sub DecInit()
    Dim i As Long
    For i = 0 To 255
        mDec(i) = -1
    Next i
    For i = 0 To 25
        mDec(65 + i) = i
        mDec(97 + i) = 26 + i
    Next i
    For i = 0 To 9
        mDec(48 + i) = 52 + i
    Next i
    mDec(43) = 62
    mDec(47) = 63
    mDecReady = True
End Sub

' Decodes the base64 text s into dest() from position pos on; returns the position after the last byte.
Private Function B64Into(ByVal s As String, ByRef dest() As Byte, ByVal pos As Long) As Long
    Dim src() As Byte, i As Long, a As Long, b As Long, c As Long, d As Long
    If Len(s) < 4 Then
        B64Into = pos
        Exit Function
    End If
    src = s
    For i = 0 To UBound(src) - 7 Step 8
        a = mDec(src(i))
        b = mDec(src(i + 2))
        c = mDec(src(i + 4))
        d = mDec(src(i + 6))
        If a < 0 Or b < 0 Then Err.Raise 5
        dest(pos) = (a * 4) Or (b \ 16)
        If c < 0 Then
            pos = pos + 1
        ElseIf d < 0 Then
            dest(pos + 1) = ((b And 15) * 16) Or (c \ 4)
            pos = pos + 2
        Else
            dest(pos + 1) = ((b And 15) * 16) Or (c \ 4)
            dest(pos + 2) = ((c And 3) * 64) Or d
            pos = pos + 3
        End If
    Next i
    B64Into = pos
End Function

' ---- files

' A relative path of a page file is used only when it stays inside the page's folder.
Private Function SafeRel(ByVal rel As String) As Boolean
    If Len(rel) = 0 Then Exit Function
    If InStr(1, rel, "..", vbBinaryCompare) > 0 Then Exit Function
    If InStr(1, rel, ":", vbBinaryCompare) > 0 Then Exit Function
    If InStr(1, rel, "\", vbBinaryCompare) > 0 Then Exit Function
    If Left$(rel, 1) = "/" Then Exit Function
    SafeRel = True
End Function

Private Function ParentOf(ByVal p As String) As String
    Dim k As Long
    k = InStrRev(p, Sep())
    If k > 1 Then ParentOf = Left$(p, k - 1)
End Function

' Writes n bytes with the file statements of VBA (this is what a Mac uses).
Public Function XhWriteBytesVba(ByVal path As String, ByRef b() As Byte, ByVal n As Long) As Boolean
    Dim f As Integer, opened As Boolean, part() As Byte, i As Long
    On Error GoTo Fail
    If Len(Dir$(path)) > 0 Then Kill path
    f = FreeFile
    Open path For Binary Access Write As #f
    opened = True
    If n > 0 Then
        If n = UBound(b) - LBound(b) + 1 Then
            Put #f, , b
        Else
            ' the array has room to spare: only the first n bytes are the file
            ReDim part(0 To n - 1)
            For i = 0 To n - 1
                part(i) = b(LBound(b) + i)
            Next i
            Put #f, , part
        End If
    End If
    Close #f
    XhWriteBytesVba = True
    Exit Function
Fail:
    On Error Resume Next
    If opened Then Close #f
End Function

Private Function VbaExists(ByVal p As String) As Boolean
    On Error Resume Next
    VbaExists = (Len(Dir$(p, vbDirectory)) > 0)
End Function

#If Mac Then

Public Function XhWriteBytes(ByVal path As String, ByRef b() As Byte, ByVal n As Long) As Boolean
    XhWriteBytes = XhWriteBytesVba(path, b, n)
End Function

Public Function XhFileExists(ByVal p As String) As Boolean
    XhFileExists = VbaExists(p)
End Function

Private Sub MakeDir(ByVal p As String)
    On Error Resume Next
    MkDir p
End Sub

Private Sub DeleteFile(ByVal p As String)
    On Error Resume Next
    Kill p
End Sub

Public Function XhEnv(ByVal name As String) As String
    XhEnv = Environ$(name)
End Function

#Else

' A path as the file functions of Windows take it. A long one (a file deep inside a page, below the folder of
' the user) is refused in its plain form, whatever the settings of the PC; with this prefix it is taken.
Private Function LongP(ByVal p As String) As String
    If Len(p) < 240 Or Left$(p, 4) = "\\?\" Then
        LongP = p
    ElseIf Left$(p, 2) = "\\" Then
        LongP = "\\?\UNC\" & Mid$(p, 3)
    ElseIf Mid$(p, 2, 2) = ":\" Then
        LongP = "\\?\" & p
    Else
        LongP = p
    End If
End Function

' A variable of the environment. Environ$ of VBA gives it in the code page of Windows: the folder of a user
' whose name has other letters comes back with "?" in their place, and nothing can be written there.
Public Function XhEnv(ByVal name As String) As String
    Dim buf As String, n As Long
    On Error Resume Next
    buf = String$(1024, vbNullChar)
    n = GetEnvironmentVariableW(StrPtr(name), StrPtr(buf), 1024)
    If n >= 1024 Then
        buf = String$(n + 1, vbNullChar)
        n = GetEnvironmentVariableW(StrPtr(name), StrPtr(buf), n + 1)
    End If
    If n > 0 And n < Len(buf) Then XhEnv = Left$(buf, n)
End Function

Private Sub DeleteFile(ByVal p As String)
    On Error Resume Next
    p = LongP(p)
    DeleteFileW StrPtr(p)
End Sub

Public Function XhWriteBytes(ByVal path As String, ByRef b() As Byte, ByVal n As Long) As Boolean
    Dim h As LongPtr, wr As Long
    On Error GoTo Fail
    path = LongP(path)
    ' write access, no sharing, always a new file, normal attributes
    h = CreateFileW(StrPtr(path), &H40000000, 0, 0, 2, &H80, 0)
    If h = 0 Or h = -1 Then Exit Function
    If n > 0 Then
        If WriteFile(h, VarPtr(b(LBound(b))), n, wr, 0) = 0 Then wr = -1
    End If
    CloseHandle h
    XhWriteBytes = (wr = n)
    Exit Function
Fail:
End Function

Public Function XhFileExists(ByVal p As String) As Boolean
    On Error Resume Next
    p = LongP(p)
    XhFileExists = (GetFileAttributesW(StrPtr(p)) <> -1)
End Function

Private Sub MakeDir(ByVal p As String)
    On Error Resume Next
    p = LongP(p)
    CreateDirectoryW StrPtr(p), 0
End Sub

#End If

' Makes the folder path with the missing folders above it. It looks upwards only as far as the first folder
' that exists: a Mac asks the user for permission when code looks at folders outside the area of Excel.
Public Sub XhMakeDirs(ByVal path As String)
    Dim s As String, p As String, k As Long, todo() As String, n As Long, i As Long
    On Error Resume Next
    s = Sep()
    p = NoEndSep(path)
    If Len(p) = 0 Then Exit Sub
    Do While Not XhFileExists(p)
        n = n + 1
        ReDim Preserve todo(1 To n)
        todo(n) = p
        k = InStrRev(p, s)
        If k <= 1 Or n > 60 Then Exit Do
        p = Left$(p, k - 1)
    Loop
    For i = n To 1 Step -1
        MakeDir todo(i)
    Next i
End Sub

' True when a file can be written into the folder d (made when missing).
Private Function CanWrite(ByVal d As String) As Boolean
    Dim b(0 To 0) As Byte, p As String
    On Error GoTo Fail
    If Len(d) = 0 Then Exit Function
    XhMakeDirs d
    p = d & Sep() & "xlhtml.probe"
    b(0) = 49
    If XhWriteBytes(p, b, 1) Then
        CanWrite = True
        DeleteFile p
    End If
    Exit Function
Fail:
End Function

Private Function NoEndSep(ByVal p As String) As String
    Do While Len(p) > 1 And Right$(p, 1) = Sep()
        p = Left$(p, Len(p) - 1)
    Loop
    NoEndSep = p
End Function

' The folder under which the files of the pages are written (found once).
Private Function CacheRoot() As String
    Dim p As String, k As Long, c(0 To 4) As String, i As Long
    If Len(mRoot) > 0 Then
        CacheRoot = mRoot
        Exit Function
    End If
    On Error Resume Next
    c(0) = NoEndSep(XhEnv("XLHTML_CACHE"))
#If Mac Then
    ' 1. the temporary folder of Excel (the browser may read it, Excel may write it without asking)
    p = NoEndSep(Environ$("TMPDIR"))
    If Len(p) > 0 Then c(1) = p & "/xl-html"
    ' 2. the folder Office shares between its programs
    p = Application.StartupPath
    k = InStr(1, p, "UBF8T346G9.Office", vbTextCompare)
    If k > 0 Then c(2) = Left$(p, k + Len("UBF8T346G9.Office") - 1) & "/xl-html"
    ' 3. next to the workbook (Excel asks for access to the folder once)
    p = ThisWorkbook.path
    If Len(p) > 0 And InStr(1, p, "://", vbBinaryCompare) = 0 Then c(3) = p & "/xl-html-files"
#Else
    p = XhEnv("LOCALAPPDATA")
    If Len(p) > 0 Then c(1) = p & "\xl-html\cache"
    p = NoEndSep(XhEnv("TEMP"))
    If Len(p) > 0 Then c(2) = p & "\xl-html"
#End If
    For i = 0 To 4
        If Len(c(i)) > 0 Then
            If CanWrite(c(i)) Then
                mRoot = c(i)
                Exit For
            End If
        End If
    Next i
    CacheRoot = mRoot
End Function

' Writes the files of page n into the folder d. Returns how many files were written, -1 when it failed.
' vbaIo: use the file statements of VBA (always on a Mac; on Windows only for the self test).
Private Function ExtractTo(ByVal n As Long, ByVal d As String, ByVal vbaIo As Boolean) As Long
    Dim ws As Worksheet, last As Long, v As Variant, r As Long, k As Long, cnt As Long
    Dim rel As String, nb As Long, nc As Long, b() As Byte, pos As Long, p As String, ok As Boolean
    On Error GoTo Fail
    Set ws = DataSheet()
    If ws Is Nothing Then GoTo Fail
    last = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    v = ws.Range(ws.Cells(1, 1), ws.Cells(last, 5)).Value
    If Not mDecReady Then DecInit
    XhMakeDirs d
    For r = XH_FIRST_ROW To last
        If CStr(v(r, 1)) = "file" Then
            If CLng(Val(CStr(v(r, 2)))) = n Then
                rel = CStr(v(r, 3))
                nb = CLng(Val(CStr(v(r, 4))))
                nc = CLng(Val(CStr(v(r, 5))))
                If Not SafeRel(rel) Then Err.Raise 5
                If nb > 0 Then
                    ReDim b(0 To nb - 1)
                    pos = 0
                    For k = 1 To nc
                        pos = B64Into(CStr(ws.Cells(r, 5 + k).Value), b, pos)
                    Next k
                    If pos <> nb Then Err.Raise 5
                Else
                    ReDim b(0 To 0)
                End If
                p = d & Sep() & Replace(rel, "/", Sep())
                XhMakeDirs ParentOf(p)
                If vbaIo Then
                    ok = XhWriteBytesVba(p, b, nb)
                Else
                    ok = XhWriteBytes(p, b, nb)
                End If
                If Not ok Then Err.Raise 75
                cnt = cnt + 1
            End If
        End If
    Next r
    ExtractTo = cnt
    Exit Function
Fail:
    LogIt "extract-fail page " & n & " " & rel & ": " & Err.Number & " " & Err.Description
    ExtractTo = -1
End Function

' The folder with the files of page n ("" when they could not be written). A folder that is complete is used
' again, also by the next Excel session (its name is the fingerprint of the page's files).
Private Function EnsureFolder(ByVal n As Long) As String
    Dim root As String, d As String, mark(0 To 0) As Byte
    On Error GoTo Fail
    If n < 1 Or n > mCount Then Exit Function
    If Len(mFolder(n)) > 0 Then
        ' (the files may be gone again: a Mac clears its temporary folder file by file, also while Excel runs)
        If XhFileExists(mFolder(n) & Sep() & Replace(mEntry(n), "/", Sep())) Then
            EnsureFolder = mFolder(n)
            Exit Function
        End If
        mFolder(n) = ""
    End If
    root = CacheRoot()
    If Len(root) = 0 Then
        LogIt "no folder to write the page files to"
        Exit Function
    End If
    d = root & Sep() & "xlhtml_" & mHash(n)
    mark(0) = 49
    If XhFileExists(d & Sep() & XH_MARK) And XhFileExists(d & Sep() & Replace(mEntry(n), "/", Sep())) Then
        XhWriteBytes d & Sep() & XH_MARK, mark, 1
    Else
        If ExtractTo(n, d, False) < 1 Then Exit Function
        If Not XhWriteBytes(d & Sep() & XH_MARK, mark, 1) Then Exit Function
        LogIt "files of page " & n & " -> " & d
    End If
    mFolder(n) = d
    EnsureFolder = d
    Exit Function
Fail:
    LogIt "folder-fail " & n & " " & Err.Number & " " & Err.Description
End Function

' ---- the cells of the workbook, for the pages (both systems)
'
' A page names cells the way a formula does: "Sheet1!B2:D9", "B2" (the sheet the page sits on) or a name of the
' workbook. Their values travel as one text: first the number of rows and of columns, then the rows (separated
' by the character 30), each with its cells (separated by the character 31). A cell is a letter for its kind
' and its text: n number, s text, b truth value, d date, x error value, e empty.

' The sheet the picture of page n is on (Nothing when there is none).
Private Function SheetOfPage(ByVal n As Long) As Worksheet
    Dim ws As Worksheet, shp As Shape
    On Error Resume Next
    If n < 1 Or n > mCount Then Exit Function
    If Len(mPgSheet(n)) > 0 Then
        Set ws = ThisWorkbook.Worksheets(mPgSheet(n))
        If Not ws Is Nothing Then Set shp = ws.Shapes("htmlArea" & n)
        If Not shp Is Nothing Then
            Set SheetOfPage = ws
            Exit Function
        End If
    End If
    For Each ws In ThisWorkbook.Worksheets
        For Each shp In ws.Shapes
            If AreaPage(shp.Name) = n Then
                mPgSheet(n) = ws.Name
                Set SheetOfPage = ws
                Exit Function
            End If
        Next shp
    Next ws
End Function

' The cells an address of page n means (Nothing when there are none). Never the sheet with the page files.
Private Function RangeOf(ByVal addr As String, ByVal n As Long) As Range
    Dim k As Long, sh As String, ws As Worksheet, rng As Range
    On Error Resume Next
    addr = Trim$(addr)
    If Len(addr) = 0 Or Len(addr) > 400 Then Exit Function
    k = InStrRev(addr, "!")
    If k > 1 Then
        sh = Left$(addr, k - 1)
        If Left$(sh, 1) = "'" And Right$(sh, 1) = "'" And Len(sh) > 2 Then sh = Replace(Mid$(sh, 2, Len(sh) - 2), "''", "'")
        Set ws = ThisWorkbook.Worksheets(sh)
        If Not ws Is Nothing Then Set rng = ws.Range(Mid$(addr, k + 1))
    Else
        Set ws = SheetOfPage(n)
        If Not ws Is Nothing Then Set rng = ws.Range(addr)
        If rng Is Nothing Then Set rng = ThisWorkbook.Names(addr).RefersToRange
        If rng Is Nothing Then Set rng = TableRange(addr)
    End If
    If rng Is Nothing Then Exit Function
    If Not rng.Worksheet.Parent Is ThisWorkbook Then Exit Function
    If rng.Worksheet.Name = XH_SHEET Then Exit Function
    Set RangeOf = rng.Areas(1)
End Function

' A table of the workbook by its name ("Sales": its rows), or a part of one ("Sales[Amount]"), on any sheet.
Private Function TableRange(ByVal addr As String) As Range
    Dim ws As Worksheet, lo As ListObject, nm As String, k As Long
    On Error Resume Next
    k = InStr(1, addr, "[", vbBinaryCompare)
    If k > 1 Then nm = Left$(addr, k - 1) Else nm = addr
    For Each ws In ThisWorkbook.Worksheets
        If ws.Name <> XH_SHEET Then
            For Each lo In ws.ListObjects
                If StrComp(lo.Name, nm, vbTextCompare) = 0 Then
                    If k > 1 Then
                        Set TableRange = ws.Range(addr)
                    ElseIf lo.DataBodyRange Is Nothing Then
                        Set TableRange = lo.Range
                    Else
                        Set TableRange = lo.DataBodyRange
                    End If
                    Exit Function
                End If
            Next lo
        End If
    Next ws
End Function

' The whole list cells belong to, with its heading row: the table they are in (without its totals row), the
' cells themselves when they are more than one, otherwise the block of filled cells around the cell.
Private Function ListOf(ByVal rng As Range) As Range
    Dim lo As ListObject, r As Range
    On Error Resume Next
    Set lo = rng.Cells(1, 1).ListObject
    If Not lo Is Nothing Then
        Set r = lo.Range
        If lo.ShowTotals Then
            If r.Rows.Count > 1 Then Set r = r.Resize(r.Rows.Count - 1)
        End If
    ElseIf rng.Cells.CountLarge > 1 Then
        Set r = rng
    Else
        Set r = rng.CurrentRegion
    End If
    If r Is Nothing Then Set r = rng
    Set ListOf = r
End Function

' The cells a page means by an address and a way of reading ("r" in it: the whole list around them).
Private Function ModeRange(ByVal addr As String, ByVal n As Long, ByVal mode As String) As Range
    Dim rng As Range
    Set rng = RangeOf(addr, n)
    If rng Is Nothing Then Exit Function
    If InStr(1, mode, "r", vbBinaryCompare) > 0 Then Set rng = ListOf(rng)
    Set ModeRange = rng
End Function

Private Function ErrText(ByVal v As Variant) As String
    On Error Resume Next
    ErrText = "#VALUE!"
    Select Case CLng(v)
        Case 2000: ErrText = "#NULL!"
        Case 2007: ErrText = "#DIV/0!"
        Case 2015: ErrText = "#VALUE!"
        Case 2023: ErrText = "#REF!"
        Case 2029: ErrText = "#NAME?"
        Case 2036: ErrText = "#NUM!"
        Case 2042: ErrText = "#N/A"
    End Select
End Function

Private Function CleanText(ByVal s As String) As String
    If InStr(1, s, mRS, vbBinaryCompare) > 0 Then s = Replace(s, mRS, " ")
    If InStr(1, s, mUS, vbBinaryCompare) > 0 Then s = Replace(s, mUS, " ")
    If InStr(1, s, mGS, vbBinaryCompare) > 0 Then s = Replace(s, mGS, " ")
    CleanText = s
End Function

Private Function CellCode(ByVal v As Variant) As String
    Select Case VarType(v)
        Case vbEmpty, vbNull
            CellCode = "e"
        Case vbString
            CellCode = "s" & CleanText(CStr(v))
        Case vbBoolean
            If v Then CellCode = "b1" Else CellCode = "b0"
        Case vbDate
            ' from the parts of the date: Format$ writes the year of the calendar Windows is set to (2569 on a Thai PC)
            CellCode = "d" & Right$("000" & Year(v), 4) & "-" & Right$("0" & Month(v), 2) & "-" & Right$("0" & Day(v), 2) & "T" & Right$("0" & Hour(v), 2) & ":" & Right$("0" & Minute(v), 2) & ":" & Right$("0" & Second(v), 2)
        Case vbError
            CellCode = "x" & ErrText(v)
        Case Else
            CellCode = "n" & Trim$(Str$(v))
    End Select
End Function

' A cell as Excel shows it (with its number format).
Private Function ShownText(ByVal c As Range) As String
    Dim s As String, v As Variant
    On Error Resume Next
    s = c.Text
    If Len(s) > 0 Then
        If AscW(s) = 35 Then
            If Len(Replace(s, "#", "")) = 0 Then
                ' the column is too narrow and Excel shows ####: the page gets the formatted number all the same
                v = c.Value
                If Not IsError(v) Then
                    Err.Clear
                    s = Application.WorksheetFunction.Text(v, c.NumberFormat)
                    If Err.Number <> 0 Then
                        s = CStr(v)
                        Err.Clear
                    End If
                End If
            End If
        End If
    End If
    ShownText = s
End Function

' Which rows of the cells are shown (a filter, or rows somebody hid, take rows away): keep(r) says it for every
' row, sig is a text that is the same exactly when the same rows are shown. Returns how many rows are shown.
Private Function ShownRows(ByVal rng As Range, ByRef keep() As Boolean, ByRef sig As String) As Long
    Dim nr As Long, vis As Range, a As Range, r As Long, r0 As Long, r1 As Long, r2 As Long, cnt As Long
    Dim runAt As Long
    nr = rng.Rows.Count
    ReDim keep(1 To nr)
    sig = ""
    On Error Resume Next
    ' 12 = the cells that are visible. Asked of a single cell, Excel would answer for the whole sheet.
    If nr > 1 Then Set vis = rng.Columns(1).SpecialCells(12)
    Err.Clear
    If vis Is Nothing Then
        ' one row, no row shown, or a sheet that does not allow the question: row by row
        For r = 1 To nr
            If Not rng.Rows(r).EntireRow.Hidden Then
                keep(r) = True
                cnt = cnt + 1
                If runAt = 0 Then runAt = r
            ElseIf runAt > 0 Then
                sig = sig & runAt & "-" & (r - 1) & ","
                runAt = 0
            End If
        Next r
        If runAt > 0 Then sig = sig & runAt & "-" & nr & ","
    Else
        r0 = rng.Row
        For Each a In vis.Areas
            r1 = a.Row - r0 + 1
            r2 = r1 + a.Rows.Count - 1
            If r1 < 1 Then r1 = 1
            If r2 > nr Then r2 = nr
            For r = r1 To r2
                If Not keep(r) Then
                    keep(r) = True
                    cnt = cnt + 1
                End If
            Next r
            sig = sig & r1 & "-" & r2 & ","
        Next a
    End If
    ShownRows = cnt
End Function

' The values of the cells as rows of text for a page: rows(0) tells how many rows and columns follow (with "m"
' in the mode also where the cells are: address, sheet, first row, and - when a filter hides rows - the rows of
' the sheet that are there), rows(1..) are the rows. rowNo(i) is the row of rng that rows(i) stands for.
' With "f" in the mode only the rows that are shown. Returns the number of rows.
Private Function ValueRows(ByVal rng As Range, ByVal mode As String, ByRef rows() As String, ByRef rowNo() As Long) As Long
    Dim nr As Long, nc As Long, r As Long, c As Long, v As Variant, oneRow() As String, keep() As Boolean
    Dim n As Long, i As Long, gaps As Boolean, head As String, list() As String, r0 As Long
    nr = rng.Rows.Count
    nc = rng.Columns.Count
    If CDbl(nr) * CDbl(nc) > 20000# Then Err.Raise 5, , "too many cells at once (20000 at most)"
    n = nr
    mVisSig = ""
    If InStr(1, mode, "f", vbBinaryCompare) > 0 Then
        n = ShownRows(rng, keep, mVisSig)
        gaps = (n < nr)
    End If
    ReDim rows(0 To n)
    ReDim rowNo(0 To n)
    ReDim oneRow(1 To nc)
    v = rng.Value
    For r = 1 To nr
        If gaps Then
            If Not keep(r) Then GoTo NextRow
        End If
        i = i + 1
        rowNo(i) = r
        If nr = 1 And nc = 1 Then
            oneRow(1) = CellCode(v)
        Else
            For c = 1 To nc
                oneRow(c) = CellCode(v(r, c))
            Next c
        End If
        rows(i) = Join(oneRow, mUS)
NextRow:
    Next r
    head = CStr(n) & mUS & CStr(nc)
    If InStr(1, mode, "m", vbBinaryCompare) > 0 Then
        r0 = rng.Row
        head = head & mUS & rng.Address(False, False) & mUS & CleanText(rng.Worksheet.Name) & mUS & CStr(r0) & mUS
        If gaps And n > 0 Then
            ReDim list(1 To n)
            For i = 1 To n
                list(i) = CStr(r0 + rowNo(i) - 1)
            Next i
            head = head & Join(list, ",")
        End If
    End If
    rows(0) = head
    ValueRows = n
End Function

' The same rows as the cells show them (with their number formats). Reading that takes Excel much longer than
' reading values, so a row whose values are what they were the last time (oldV) keeps the text it had then
' (oldT): only the rows that changed are read again.
Private Sub TextRows(ByVal rng As Range, ByVal n As Long, ByRef rowNo() As Long, ByRef vrows() As String, ByRef trows() As String, ByVal reuse As Boolean, ByRef oldV() As String, ByRef oldT() As String)
    Dim nc As Long, i As Long, c As Long, oneRow() As String, cl As Range, can As Boolean
    nc = rng.Columns.Count
    ReDim trows(0 To n)
    ReDim oneRow(1 To nc)
    trows(0) = vrows(0)
    If reuse Then
        If UBound(oldV) = n And UBound(oldT) = n Then can = (oldV(0) = vrows(0))
    End If
    For i = 1 To n
        If can Then
            If oldV(i) = vrows(i) Then
                trows(i) = oldT(i)
                GoTo NextRow
            End If
        End If
        c = 0
        For Each cl In rng.Rows(rowNo(i)).Cells
            c = c + 1
            oneRow(c) = "s" & CleanText(ShownText(cl))
        Next cl
        trows(i) = Join(oneRow, mUS)
NextRow:
    Next i
End Sub

' What a page gets for cells. mode: "t" the texts as the cells show them, "b" both (the values, then the
' texts), otherwise the values; see ValueRows for "f" and "m".
' has: sig and txt are what a page got the last time (its values, its texts); they are brought up to date, and
' "" comes back when the page already has exactly this. deep: read every text again (a number format may have
' changed although no value did).
' allV, allT (for a list that follows a filter): the values and the texts every row of the list had when it was
' last read, also the rows that are hidden now.
Private Function ReadCode(ByVal rng As Range, ByVal mode As String, ByVal has As Boolean, ByVal deep As Boolean, ByRef sig As String, ByRef txt As String, ByRef allV As String, ByRef allT As String) As String
    Dim vrows() As String, trows() As String, rowNo() As Long, n As Long, vcode As String, tcode As String
    Dim oldV() As String, oldT() As String, reuse As Boolean, both As Boolean, same As Boolean, nr As Long
    both = (InStr(1, mode, "b", vbBinaryCompare) > 0)
    n = ValueRows(rng, mode, vrows, rowNo)
    vcode = Join(vrows, mRS)
    If Not both And InStr(1, mode, "t", vbBinaryCompare) = 0 Then
        If has Then
            If vcode = sig Then Exit Function
            sig = vcode
        End If
        ReadCode = vcode
        Exit Function
    End If
    If has And Not deep Then
        If vcode = sig Then Exit Function
    End If
    If has And InStr(1, mode, "f", vbBinaryCompare) > 0 Then
        ' a filter lets rows come and go: a row that comes back with the values it had keeps its texts
        nr = rng.Rows.Count
        If Not deep And Len(allV) > 0 Then
            oldV = Split(allV, mRS)
            oldT = Split(allT, mRS)
            reuse = (UBound(oldV) = nr And UBound(oldT) = nr)
        End If
        If Not reuse Then
            ReDim oldV(0 To nr)
            ReDim oldT(0 To nr)
        End If
        TextRowsF rng, n, rowNo, vrows, trows, oldV, oldT
        allV = Join(oldV, mRS)
        allT = Join(oldT, mRS)
    Else
        If has And Not deep Then
            If Len(txt) > 1 Then
                oldV = Split(sig, mRS)
                oldT = Split(txt, mRS)
                reuse = True
            End If
        End If
        TextRows rng, n, rowNo, vrows, trows, reuse, oldV, oldT
    End If
    tcode = Join(trows, mRS)
    If has Then
        same = (tcode = txt)
        If both Then same = same And (vcode = sig)
        sig = vcode
        txt = tcode
        If same Then Exit Function
    End If
    If both Then
        ReadCode = vcode & mGS & tcode
    Else
        ReadCode = tcode
    End If
End Function

' The texts of the rows of a list that follows a filter. cv(r), ct(r): the values and the texts row r of the
' list had when it was last read; a row that still has those values keeps its texts, the others are read and
' noted.
Private Sub TextRowsF(ByVal rng As Range, ByVal n As Long, ByRef rowNo() As Long, ByRef vrows() As String, ByRef trows() As String, ByRef cv() As String, ByRef ct() As String)
    Dim nc As Long, i As Long, c As Long, r As Long, oneRow() As String, cl As Range
    nc = rng.Columns.Count
    ReDim trows(0 To n)
    ReDim oneRow(1 To nc)
    trows(0) = vrows(0)
    For i = 1 To n
        r = rowNo(i)
        If Len(ct(r)) > 0 Then
            If cv(r) = vrows(i) Then
                trows(i) = ct(r)
                GoTo NextRow
            End If
        End If
        c = 0
        For Each cl In rng.Rows(r).Cells
            c = c + 1
            oneRow(c) = "s" & CleanText(ShownText(cl))
        Next cl
        trows(i) = Join(oneRow, mUS)
        cv(r) = vrows(i)
        ct(r) = trows(i)
NextRow:
    Next i
End Sub

' For a single reading (nothing to compare with).
Private Function RangeCode(ByVal rng As Range, ByVal mode As String) As String
    Dim a As String, b As String, c As String, d As String
    RangeCode = ReadCode(rng, mode, False, True, a, b, c, d)
End Function

Private Function Since(ByVal t0 As Single) As Single
    Dim el As Single
    el = Timer - t0
    If el < 0 Then el = el + 86400!
    Since = el
End Function

Private Sub BufNeed(ByVal more As Long)
    If mBufN + more > UBound(mBuf) + 1 Then ReDim Preserve mBuf(0 To (mBufN + more) * 2 + 1024)
End Sub

Private Sub BufAscii(ByVal s As String)
    Dim i As Long
    BufNeed Len(s)
    For i = 1 To Len(s)
        mBuf(mBufN) = AscW(Mid$(s, i, 1)) And &H7F
        mBufN = mBufN + 1
    Next i
End Sub

' s as a JavaScript text in plain ASCII (every other character as \uXXXX).
Private Sub BufJs(ByVal s As String)
    Dim src() As Byte, i As Long, c As Long, h As String
    BufNeed Len(s) * 6 + 2
    mBuf(mBufN) = 34
    mBufN = mBufN + 1
    If Len(s) > 0 Then
        src = s
        For i = 0 To UBound(src) - 1 Step 2
            c = src(i) + 256& * src(i + 1)
            If c >= 32 And c < 127 And c <> 34 And c <> 92 And c <> 60 Then
                mBuf(mBufN) = c
                mBufN = mBufN + 1
            Else
                h = Right$("000" & Hex$(c), 4)
                mBuf(mBufN) = 92
                mBuf(mBufN + 1) = 117
                mBuf(mBufN + 2) = Asc(Mid$(h, 1, 1))
                mBuf(mBufN + 3) = Asc(Mid$(h, 2, 1))
                mBuf(mBufN + 4) = Asc(Mid$(h, 3, 1))
                mBuf(mBufN + 5) = Asc(Mid$(h, 4, 1))
                mBufN = mBufN + 6
            End If
        Next i
    End If
    mBuf(mBufN) = 34
    mBufN = mBufN + 1
End Sub

' For a page that is opened in a browser: the values of the cells the page uses, as they are now, are written
' next to its files (xl-snapshot.js). In a browser the page cannot reach Excel; it shows these values, and
' looks at the file again from time to time. Nothing is written when nothing changed since the last time.
Private Sub WriteSnapshot(ByVal n As Long, ByVal d As String)
    Dim ws As Worksheet, last As Long, r As Long, c As Long, k As String, rng As Range, code As String
    Dim some As Boolean, sig As String, bar As Long
    On Error GoTo Fail
    Set ws = DataSheet()
    last = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    ReDim mBuf(0 To 4095)
    mBufN = 0
    BufAscii "window.__xlSnapshot={"
    For r = XH_FIRST_ROW To last
        If CStr(ws.Cells(r, 1).Value) = "snap" Then
            If CLng(Val(CStr(ws.Cells(r, 2).Value))) = n Then
                For c = 3 To 2000
                    k = CStr(ws.Cells(r, c).Value)
                    If Len(k) < 3 Then Exit For
                    ' "<how>|<cells>"
                    bar = InStr(1, k, "|", vbBinaryCompare)
                    code = ""
                    Set rng = Nothing
                    If bar > 1 Then Set rng = ModeRange(Mid$(k, bar + 1), n, Left$(k, bar - 1))
                    If Not rng Is Nothing Then code = SnapCode(rng, Left$(k, bar - 1))
                    If Len(code) > 0 Then
                        BufJs k
                        BufAscii ":"
                        BufJs code
                        BufAscii ","
                        sig = sig & k & mRS & code & mRS
                        some = True
                    End If
                Next c
            End If
        End If
    Next r
    If Not some Then Exit Sub
    If mSnapOn(n) And sig = mSnapSig(n) Then Exit Sub
    BufAscii "};"
    If XhWriteBytes(d & Sep() & "xl-snapshot.js", mBuf, mBufN) Then
        mSnapSig(n) = sig
        mSnapOn(n) = True
        mSnapAny = True
    Else
        LogIt "snapshot not written"
    End If
    Exit Sub
Fail:
    LogIt "snapshot-fail " & Err.Number & " " & Err.Description
End Sub

Private Function SnapCode(ByVal rng As Range, ByVal mode As String) As String
    On Error Resume Next
    SnapCode = RangeCode(rng, mode)
End Function

' Cells changed: the values of the pages that are open in a browser are written again. Not more often than a
' few times a second; what is left over is written with the next event (force).
Private Sub SnapRefresh(ByVal force As Boolean)
    Dim n As Long
    On Error Resume Next
    If Not mSnapAny Then Exit Sub
    If Not force Then
        If Since(mSnapAt) < 0.3 Then
            mSnapStale = True
            Exit Sub
        End If
    End If
    mSnapStale = False
    mSnapAt = Timer
    For n = 1 To mCount
        If mSnapOn(n) Then
            If Len(mFolder(n)) > 0 Then WriteSnapshot n, mFolder(n)
        End If
    Next n
End Sub

' ---- a check of what every system shares (and a Mac depends on)

Private Sub KillQuiet(ByVal p As String)
    On Error Resume Next
    Kill p
End Sub

' Removes the (emptied) folders of page n below d, and d itself.
Private Sub RemoveDirs(ByVal d As String, ByVal n As Long)
    Dim ws As Worksheet, last As Long, r As Long, rel As String, k As Long, pass As Long
    On Error Resume Next
    Set ws = DataSheet()
    last = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    For pass = 1 To 2
        For r = XH_FIRST_ROW To last
            If CStr(ws.Cells(r, 1).Value) = "file" Then
                If CLng(Val(CStr(ws.Cells(r, 2).Value))) = n Then
                    rel = CStr(ws.Cells(r, 3).Value)
                    k = InStrRev(rel, "/")
                    Do While k > 1
                        rel = Left$(rel, k - 1)
                        RmDir d & Sep() & Replace(rel, "/", Sep())
                        k = InStrRev(rel, "/")
                    Loop
                End If
            End If
        Next r
    Next pass
    RmDir d
End Sub

' True when the check below can say something about page n on this computer. It writes with the file
' statements of VBA, as a Mac does. On Windows these take neither a name with letters outside the code page of
' the PC nor a path of 260 characters or more (the page itself is written another way there: XhWriteBytes).
Private Function VbaCanTry(ByVal d As String, ByVal n As Long, ByVal ws As Worksheet, ByVal last As Long) As Boolean
#If Mac Then
    VbaCanTry = True
#Else
    Dim r As Long, p As String
    On Error GoTo Fail
    For r = XH_FIRST_ROW To last
        If CStr(ws.Cells(r, 1).Value) = "file" Then
            If CLng(Val(CStr(ws.Cells(r, 2).Value))) = n Then
                p = d & Sep() & CStr(ws.Cells(r, 3).Value)
                If Len(p) > 258 Then Exit Function
                If StrConv(StrConv(p, vbFromUnicode), vbUnicode) <> p Then Exit Function
            End If
        End If
    Next r
    VbaCanTry = True
Fail:
#End If
End Function

' The page files are decoded and written with the file statements of VBA (the only way a Mac has) into a
' test folder, their sizes are compared with the list, and the test folder is removed again.
' "OK ...", "FAIL ...", or "SKIP ..." when the check cannot be made on this PC (VbaCanTry).
Public Function XlHtml_SelfTest() As String
    Dim i As Long, d As String, cnt As Long, total As Long, ws As Worksheet, last As Long, r As Long
    Dim bad As String, p As String, want As Long, rel As String, skip As String
    On Error GoTo Fail
    If Not LoadData() Then
        XlHtml_SelfTest = "FAIL no pages"
        Exit Function
    End If
    If Len(CacheRoot()) = 0 Then
        XlHtml_SelfTest = "FAIL no folder that can be written to"
        Exit Function
    End If
    Set ws = DataSheet()
    last = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    For i = 1 To mCount
        If mHas(i) And mKind(i) <> "url" Then
            d = CacheRoot() & Sep() & "selftest_" & mHash(i)
            If Not VbaCanTry(d, i, ws, last) Then
                skip = skip & "page " & i & "; "
            Else
                cnt = ExtractTo(i, d, True)
                If cnt < 1 Then
                    bad = bad & "page " & i & " not written; "
                Else
                    total = total + cnt
                End If
                For r = XH_FIRST_ROW To last
                    If CStr(ws.Cells(r, 1).Value) = "file" Then
                        If CLng(Val(CStr(ws.Cells(r, 2).Value))) = i Then
                            rel = CStr(ws.Cells(r, 3).Value)
                            p = d & Sep() & Replace(rel, "/", Sep())
                            want = CLng(Val(CStr(ws.Cells(r, 4).Value)))
                            If cnt >= 1 Then
                                If Not VbaExists(p) Then
                                    bad = bad & "missing " & rel & "; "
                                ElseIf FileLen(p) <> want Then
                                    bad = bad & "size of " & rel & " is " & FileLen(p) & ", not " & want & "; "
                                End If
                            End If
                            KillQuiet p
                        End If
                    End If
                Next r
                RemoveDirs d, i
            End If
        End If
    Next i
    If Len(skip) > 0 Then skip = "not checked on this PC (a path too long or with letters the file statements of VBA do not take on Windows): " & skip
    If Len(bad) > 0 Then
        XlHtml_SelfTest = "FAIL " & bad
    ElseIf total = 0 And Len(skip) > 0 Then
        XlHtml_SelfTest = "SKIP " & skip
    Else
        XlHtml_SelfTest = "OK " & total & " file(s) written with plain VBA and checked, folder " & CacheRoot()
        If Len(skip) > 0 Then XlHtml_SelfTest = XlHtml_SelfTest & "; " & skip
    End If
    Exit Function
Fail:
    XlHtml_SelfTest = "FAIL " & Err.Number & " " & Err.Description & " " & bad
End Function

' For troubleshooting, on any system: run the macro XlHtml_Check (Alt+F8, on a Mac Tools > Macro > Macros).
' It shows what this computer can do with the pages of the workbook.
Public Sub XlHtml_Check()
    Dim s As String
    On Error Resume Next
    s = XlHtml_SelfTest() & vbLf & vbLf & XlHtml_Status()
    If Len(s) > 900 Then s = Left$(s, 900) & " ..."
    MsgBox s, vbInformation, "xl-html " & XH_VERSION
End Sub

' ---- the browser of the computer (the way of a Mac; the way of a Windows PC without the engine)

' Prepares page n for a browser - its files, and the values its cells have now - and returns what to open
' ("" when that failed). A click on a Mac does this and then opens the file.
Public Function XlHtml_Export(ByVal n As Long) As String
    Dim d As String
    On Error Resume Next
    If Not LoadData() Then Exit Function
    If n < 1 Or n > mCount Then Exit Function
    If mKind(n) = "url" Then
        XlHtml_Export = mEntry(n)
        Exit Function
    End If
    d = EnsureFolder(n)
    If Len(d) = 0 Then Exit Function
    mSnapOn(n) = False
    WriteSnapshot n, d
    If mSnapOn(n) Then
        ' from now on changed cells are passed on to this page (the events of Excel tell when)
        If mEvents Is Nothing Then
            Set mEvents = New clsXlEvents
            Set mEvents.App = Application
        End If
    End If
    XlHtml_Export = d & Sep() & Replace(mEntry(n), "/", Sep())
End Function

Private Sub OpenInBrowser(ByVal n As Long)
    Dim target As String
    On Error Resume Next
    If n < 1 Or n > mCount Then Exit Sub
    target = XlHtml_Export(n)
    If Len(target) = 0 Then
        MsgBox U(MSG_OPENFAIL) & vbLf & "(" & mLog & ")", vbExclamation, "xl-html"
        Exit Sub
    End If
    If Not OsOpen(target, mKind(n) = "url") Then MsgBox U(MSG_OPENFAIL) & vbLf & vbLf & target, vbExclamation, "xl-html"
End Sub

#If Mac Then

' Runs a command line in the shell of the Mac; returns its exit status (0 = fine), -1 when it could not run.
Private Function MacShell(ByVal cmd As String) As Long
    Dim f As LongPtr
    On Error GoTo Fail
    f = xh_popen(cmd, "r")
    If f = 0 Then
        MacShell = -1
        Exit Function
    End If
    MacShell = xh_pclose(f)
    Exit Function
Fail:
    MacShell = -1
End Function

Private Function ShQuote(ByVal s As String) As String
    ShQuote = "'" & Replace(s, "'", "'\''") & "'"
End Function

Private Function OsOpen(ByVal target As String, ByVal isUrl As Boolean) As Boolean
    Dim link As String
    ' 1. "open" hands the file to the browser the user has chosen
    If MacShell("/usr/bin/open " & ShQuote(target)) = 0 Then
        OsOpen = True
        Exit Function
    End If
    ' 2. Excel's own way
    On Error Resume Next
    If isUrl Then
        link = target
    Else
        link = "file://" & Replace(target, " ", "%20")
    End If
    Err.Clear
    ThisWorkbook.FollowHyperlink link
    OsOpen = (Err.Number = 0)
    If Not OsOpen Then LogIt "open-fail " & Err.Number & " " & Err.Description
End Function

Public Function XlHtml_Status() As String
    On Error Resume Next
    LoadData
    XlHtml_Status = "xl-html " & XH_VERSION & " (Mac) pages=" & mCount & " folder=" & CacheRoot() & vbLf & mLog
End Function

#Else

Private Function OsOpen(ByVal target As String, ByVal isUrl As Boolean) As Boolean
    On Error Resume Next
    OsOpen = (ShellExecuteW(0, StrPtr("open"), StrPtr(target), 0, 0, 1) > 32)
End Function

' =========================================================================== Windows: the page on the sheet

' Removes page folders that no workbook has used for a month.
Private Sub CleanCache()
    Dim fso As Object, f As Object, root As String, t As Date, old As Boolean
    On Error Resume Next
    root = CacheRoot()
    If Len(root) = 0 Then Exit Sub
    Set fso = CreateObject("Scripting.FileSystemObject")
    If fso Is Nothing Then Exit Sub
    If Not fso.FolderExists(root) Then Exit Sub
    For Each f In fso.GetFolder(root).SubFolders
        If Left$(f.Name, 7) = "xlhtml_" Then
            old = False
            If fso.FileExists(f.path & "\" & XH_MARK) Then
                t = fso.GetFile(f.path & "\" & XH_MARK).DateLastModified
                old = (Now - t > 30)
            Else
                old = (Now - f.DateLastModified > 1)
            End If
            If old Then fso.DeleteFolder f.path, True
        End If
    Next f
    ' drawings of pages (for the still pictures) that are older than a day
    For Each f In fso.GetFolder(root).Files
        If Left$(f.Name, 6) = "xlpic_" Then
            If Now - f.DateLastModified > 1 Then fso.DeleteFile f.path, True
        End If
    Next f
End Sub

' ---- time, and how long the work takes

' Milliseconds since this code first asked (a fine clock; Timer of VBA moves in steps of 1/64 second).
Private Function NowMs() As Double
    Dim c As Currency
    If mPfFreq = 0 Then
        QueryPerformanceFrequency mPfFreq
        QueryPerformanceCounter mPfT0
    End If
    If mPfFreq = 0 Then
        NowMs = CDbl(Timer) * 1000#
        Exit Function
    End If
    QueryPerformanceCounter c
    NowMs = CDbl(c - mPfT0) / CDbl(mPfFreq) * 1000#
End Function

Private Sub PfAdd(ByVal what As Long, ByVal t0 As Double)
    Dim ms As Double
    ms = NowMs() - t0
    If ms < 0 Then Exit Sub
    mPfN(what) = mPfN(what) + 1
    mPfSum(what) = mPfSum(what) + ms
    If ms > mPfMax(what) Then mPfMax(what) = ms
End Sub

' How long the work of this code takes, in milliseconds: a beat of the timer (following the sheet), passing
' changed cells on to the pages, a write of a page into the cells. reset: start counting anew.
Public Function XlHtml_Perf(Optional ByVal reset As Boolean = False) As String
    Dim i As Long, s As String, avg As Double, nm As Variant
    On Error Resume Next
    nm = Array("tick", "push", "write")
    For i = 0 To 2
        avg = 0
        If mPfN(i) > 0 Then avg = mPfSum(i) / mPfN(i)
        s = s & nm(i) & " n=" & mPfN(i) & " avg=" & Trim$(Str$(Round(avg, 3))) & " max=" & Trim$(Str$(Round(mPfMax(i), 3))) & "; "
        If reset Then
            mPfN(i) = 0
            mPfSum(i) = 0
            mPfMax(i) = 0
        End If
    Next i
    XlHtml_Perf = s
End Function

Private Function WinText(ByVal h As LongPtr) As String
    Dim buf As String, n As Long
    On Error Resume Next
    buf = String$(520, vbNullChar)
    n = GetWindowTextW(h, StrPtr(buf), 512)
    If n > 0 Then WinText = Left$(buf, n)
End Function

' The window of this workbook the pages are shown in.
Private Function OwnWindow() As Window
    On Error Resume Next
    If ThisWorkbook.Windows.Count > 0 Then
        If ThisWorkbook.Windows(1).Visible Then Set OwnWindow = ThisWorkbook.Windows(1)
    End If
End Function

' The sheet area (class EXCEL7) of a workbook window.
Private Function Excel7Of(ByVal win As Window) As LongPtr
    Dim hMain As LongPtr, hDesk As LongPtr, h As LongPtr, first As LongPtr, cap As String
    On Error Resume Next
    hMain = win.hWnd
    If hMain = 0 Then Exit Function
    hDesk = FindWindowExW(hMain, 0, StrPtr("XLDESK"), 0)
    If hDesk = 0 Then Exit Function
    cap = win.Caption
    h = FindWindowExW(hDesk, 0, StrPtr("EXCEL7"), 0)
    Do While h <> 0
        If IsWindowVisible(h) <> 0 Then
            If first = 0 Then first = h
            If WinText(h) = cap Then
                Excel7Of = h
                Exit Function
            End If
        End If
        h = FindWindowExW(hDesk, h, StrPtr("EXCEL7"), 0)
    Loop
    Excel7Of = first
End Function

' The pane of the window a shape belongs to. A window with frozen rows or columns has up to four panes, and
' each scrolls by itself (the frozen ones not at all): a page that starts in the frozen part stays with it.
Private Function PaneOf(ByVal win As Window, ByVal shp As Shape) As Long
    Dim np As Long, sr As Long, sc As Long, rowG As Long, colG As Long, tl As Range, p As Long
    On Error Resume Next
    np = win.Panes.Count
    If np < 1 Then np = 1
    If np > 4 Then np = 4
    PaneOf = np
    If np < 2 Then Exit Function
    If Not win.FreezePanes Then Exit Function
    sr = win.SplitRow
    sc = win.SplitColumn
    Set tl = shp.TopLeftCell
    If tl Is Nothing Then Exit Function
    rowG = 2
    colG = 2
    If sr > 0 Then
        If tl.Row < win.Panes(1).ScrollRow + sr Then rowG = 1
    End If
    If sc > 0 Then
        If tl.Column < win.Panes(1).ScrollColumn + sc Then colG = 1
    End If
    ' the panes are counted from left to right, then from top to bottom
    p = np
    If sr > 0 And sc > 0 Then
        p = (rowG - 1) * 2 + colG
    ElseIf sr > 0 Then
        p = rowG
    ElseIf sc > 0 Then
        p = colG
    End If
    If p < 1 Or p > np Then p = np
    PaneOf = p
End Function

' The part of the sheet window in which pane p shows cells (without headings, scroll bars and sheet tabs), in
' its pixels. A pane of frozen rows or columns ends where the pane next to it begins.
Private Sub GetClip(ByVal win As Window, ByVal h7 As LongPtr, ByVal p As Long, ByRef clip As RECT_T)
    Dim pn As Pane, vr As Range, pt As POINT_T, h As LongPtr, r As RECT_T, a As POINT_T, b As POINT_T
    Dim sawH As Boolean, dpi As Long, np As Long, sr As Long, sc As Long, toRight As Long, below As Long
    GetClientRect h7, clip
    np = win.Panes.Count
    If p < 1 Or p > np Then p = np
    If p < np Then
        If win.FreezePanes Then
            sr = win.SplitRow
            sc = win.SplitColumn
            If sr > 0 And sc > 0 Then
                If p = 1 Or p = 3 Then toRight = p + 1
                If p = 1 Or p = 2 Then below = p + 2
            ElseIf sc > 0 Then
                toRight = p + 1
            ElseIf sr > 0 Then
                below = p + 1
            End If
            If toRight > 0 And toRight <= np Then
                Set pn = win.Panes(toRight)
                pt.x = pn.PointsToScreenPixelsX(pn.VisibleRange.Left)
                pt.y = 0
                ScreenToClient h7, pt
                If pt.x < clip.Right Then clip.Right = pt.x
            End If
            If below > 0 And below <= np Then
                Set pn = win.Panes(below)
                pt.x = 0
                pt.y = pn.PointsToScreenPixelsY(pn.VisibleRange.Top)
                ScreenToClient h7, pt
                If pt.y < clip.Bottom Then clip.Bottom = pt.y
            End If
        End If
    End If
    Set pn = win.Panes(p)
    Set vr = pn.VisibleRange
    pt.x = pn.PointsToScreenPixelsX(vr.Left)
    pt.y = pn.PointsToScreenPixelsY(vr.Top)
    ScreenToClient h7, pt
    If pt.x > clip.Left Then clip.Left = pt.x
    If pt.y > clip.Top Then clip.Top = pt.y
    h = FindWindowExW(h7, 0, StrPtr("NUIScrollbar"), 0)
    Do While h <> 0
        If IsWindowVisible(h) <> 0 Then
            GetWindowRect h, r
            a.x = r.Left
            a.y = r.Top
            b.x = r.Right
            b.y = r.Bottom
            ScreenToClient h7, a
            ScreenToClient h7, b
            If (b.y - a.y) > (b.x - a.x) Then
                If a.x < clip.Right Then clip.Right = a.x
            Else
                sawH = True
                If a.y < clip.Bottom Then clip.Bottom = a.y
            End If
        End If
        h = FindWindowExW(h7, h, StrPtr("NUIScrollbar"), 0)
    Loop
    If Not sawH Then
        ' no horizontal scroll bar: the row of sheet tabs still takes the bottom edge
        If win.DisplayWorkbookTabs Then
            On Error Resume Next
            dpi = GetDpiForWindow(h7)
            If Err.Number <> 0 Or dpi < 48 Then dpi = 96
            Err.Clear
            clip.Bottom = clip.Bottom - CLng(21# * dpi / 96#)
        End If
    End If
End Sub

' Where a shape is on screen (as pane p of the window shows it): pixels of the sheet window. False when that
' cannot be told.
Private Function AreaRect(ByVal win As Window, ByVal h7 As LongPtr, ByVal shp As Shape, ByVal p As Long, ByRef x As Long, ByRef y As Long, ByRef w As Long, ByRef h As Long) As Boolean
    Dim pn As Pane, a As POINT_T, b As POINT_T
    On Error GoTo Fail
    Set pn = win.Panes(p)
    a.x = pn.PointsToScreenPixelsX(shp.Left)
    a.y = pn.PointsToScreenPixelsY(shp.Top)
    b.x = pn.PointsToScreenPixelsX(shp.Left + shp.Width)
    b.y = pn.PointsToScreenPixelsY(shp.Top + shp.Height)
    ScreenToClient h7, a
    ScreenToClient h7, b
    x = a.x
    y = a.y
    w = b.x - a.x
    h = b.y - a.y
    AreaRect = (w > 0 And h > 0)
    Exit Function
Fail:
End Function

' The pictures of the pages on a sheet.
Private Sub ScanAreas(ByVal ws As Object)
    Dim shp As Shape, n As Long, nm As String, i As Long, dup As Boolean
    mAreaN = 0
    mAreaSheet = ws.Name
    mScanAt = Timer
    For Each shp In ws.Shapes
        nm = shp.Name
        n = AreaPage(nm)
        If n >= 1 And n <= mCount Then
            If mHas(n) And shp.Visible Then
                dup = False
                For i = 1 To mAreaN
                    If mAreaPage(i) = n Then dup = True
                Next i
                If Not dup Then
                    mAreaN = mAreaN + 1
                    ReDim Preserve mAreaPage(1 To mAreaN)
                    ReDim Preserve mAreaName(1 To mAreaN)
                    mAreaPage(mAreaN) = n
                    mAreaName(mAreaN) = nm
                End If
            End If
        End If
    Next shp
    mFastOk = False
    If mAreaN > 0 Then
        ReDim mAreaShp(1 To mAreaN)
        ReDim mAreaPane(1 To mAreaN)
    End If
End Sub

' Container of a view: a child of the sheet window, made in that window's DPI context. It clips the view
' (a page that is partly scrolled out of sight shows only its visible part).
Private Function MakeBox(ByVal hHost As LongPtr) As LongPtr
    Dim oldCtx As LongPtr, gotCtx As Boolean
    On Error Resume Next
    oldCtx = SetThreadDpiAwarenessContext(GetWindowDpiAwarenessContext(hHost))
    gotCtx = (Err.Number = 0 And oldCtx <> 0)
    Err.Clear
    ' child window that clips its children and siblings; an owner-drawn static paints nothing itself
    MakeBox = CreateWindowExW(0, StrPtr("Static"), StrPtr(XH_TOKEN), &H40000000 Or &H2000000 Or &H4000000 Or &HD&, 0, 0, 16, 16, hHost, 0, 0, 0)
    If gotCtx Then SetThreadDpiAwarenessContext oldCtx
    Err.Clear
End Function

' Containers in the sheet window that no longer belong to running code (the project was reset) are removed.
Private Sub SweepBoxes(ByVal h7 As LongPtr)
    Dim h As LongPtr, nxt As LongPtr, i As Long, mine As Boolean, guard As Long
    On Error Resume Next
    h = FindWindowExW(h7, 0, StrPtr("Static"), StrPtr(XH_TOKEN))
    Do While h <> 0 And guard < 600
        guard = guard + 1
        nxt = FindWindowExW(h7, h, StrPtr("Static"), StrPtr(XH_TOKEN))
        mine = False
        If mUp Then
            For i = 1 To mCount
                If mBox(i) = h Then mine = True
            Next i
        End If
        If Not mine Then DestroyWindow h
        h = nxt
    Loop
End Sub

Private Function EngineUp() As Boolean
    If mUp Then
        EngineUp = True
        Exit Function
    End If
    If mEngineBad Then Exit Function
    If Not WvStart() Then
        mEngineBad = True
        LogIt "engine-off: " & WvWhy
        Exit Function
    End If
    WvSetup mCount
    ReDim mBox(1 To mCount)
    ReDim mState(1 To mCount)
    ReDim mShown(1 To mCount)
    ReDim mWarm(1 To mCount)
    ReDim mWarmAt(1 To mCount)
    ReDim mSince(1 To mCount)
    ReDim mFx(1 To mCount)
    ReDim mFy(1 To mCount)
    ReDim mFw(1 To mCount)
    ReDim mFh(1 To mCount)
    ReDim mVx(1 To mCount)
    ReDim mVy(1 To mCount)
    ReDim mVw(1 To mCount)
    ReDim mVh(1 To mCount)
    ReDim mZoomF(1 To mCount)
    ReDim mErr(1 To mCount)
    mHost = 0
    mUp = True
    LogIt "engine up"
    EngineUp = True
End Function

' Timer callback: keeps the views on their pictures.
Private Sub XhTickProc(ByVal hWnd As LongPtr, ByVal uMsg As Long, ByVal idEvent As LongPtr, ByVal dwTime As Long)
    On Error Resume Next
    If mTick = 0 Or idEvent <> mTick Then
        ' a timer of code that is gone (the project was reset)
        KillTimer 0, idEvent
        Exit Sub
    End If
    If mBusy Then Exit Sub
    mTicks = mTicks + 1
    XhSync "tick"
End Sub

' How long ago the person last moved the mouse or pressed a key (anywhere), in milliseconds.
Private Function InputAgo() As Double
    Dim li As LASTINPUT_T, d As Double
    On Error Resume Next
    If mFakeOn Then
        InputAgo = mFakeAgo
        Exit Function
    End If
    InputAgo = 100000#
    li.cbSize = 8
    If GetLastInputInfo(li) = 0 Then Exit Function
    d = CDbl(GetTickCount()) - CDbl(li.dwTime)
    If d < 0 Then d = d + 4294967296#
    InputAgo = d
End Function

Private Sub StartTick()
    Dim ms As Long, fg As LongPtr
    On Error Resume Next
    ' as quick as the screen while something moves (the view follows the sheet) and while the person is doing
    ' something with mouse or keys (a scroll that begins is followed at once), calm while nothing happens, and
    ' slow while the person works in another program
    ms = 50
    If mMoved Then
        If Since(mMovedAt) < 0.8 Then
            ms = 10
        Else
            mMoved = False
        End If
    End If
    If ms > 10 Then
        fg = GetForegroundWindow()
        If fg <> 0 And mTop <> 0 And fg <> mTop Then
            ms = 200
        ElseIf InputAgo() < 1500# Then
            ms = 16
        End If
    End If
    If mTick <> 0 And ms = mTickMs Then Exit Sub
    If mTick <> 0 Then KillTimer 0, mTick
    mTickMs = ms
    mTick = SetTimer(0, 0, ms, AddressOf XhTickProc)
End Sub

Private Sub StopTick()
    On Error Resume Next
    If mTick <> 0 Then KillTimer 0, mTick
    mTick = 0
    mTickMs = 0
End Sub

Private Sub HidePage(ByVal n As Long)
    On Error Resume Next
    If Not mUp Then Exit Sub
    If n < 1 Or n > mCount Then Exit Sub
    If mShown(n) Or mWarm(n) Then
        If mBox(n) <> 0 Then ShowWindow mBox(n), 0
        WvVisible n, False
        mShown(n) = False
        mWarm(n) = False
    End If
End Sub

Private Sub HideAll()
    Dim i As Long
    On Error Resume Next
    If Not mUp Then Exit Sub
    For i = 1 To mCount
        HidePage i
    Next i
End Sub

' The views and their containers go (the sheet window changed); the engine stays.
Private Sub DropBoxes()
    Dim i As Long
    On Error Resume Next
    If Not mUp Then Exit Sub
    For i = 1 To mCount
        WvDrop i
        If mBox(i) <> 0 Then
            If IsWindow(mBox(i)) <> 0 Then DestroyWindow mBox(i)
        End If
        mBox(i) = 0
        mState(i) = 0
        mShown(i) = False
        mWarm(i) = False
        mZoomF(i) = 0
        mSelOn(i) = False
    Next i
    For i = 1 To mWN
        Set mWRng(i) = Nothing
    Next i
    mWN = 0
    mFiltN = 0
    mSelN = 0
    mHeldAt = 0
    mPicBusy = 0
    WvSnapEnd ""
End Sub

' Everything of the engine goes. The next XhSync starts it again.
Private Sub XhDown()
    On Error Resume Next
    StopTick
    If mKeySet Then
        Application.OnKey "^+h"
        mKeySet = False
    End If
    If mUp Then
        DropBoxes
        WvStop
        mUp = False
        LogIt "engine down"
    End If
    mHost = 0
    mAreaN = 0
    mAreaSheet = ""
    mStopAsked = False
End Sub

Private Function UrlPath(ByVal rel As String) As String
    Dim i As Long, c As Long, r As String, ch As String
    For i = 1 To Len(rel)
        ch = Mid$(rel, i, 1)
        c = AscW(ch)
        If c < 0 Then c = c + 65536
        If (c >= 48 And c <= 57) Or (c >= 65 And c <= 90) Or (c >= 97 And c <= 122) Or ch = "-" Or ch = "." Or ch = "_" Or ch = "~" Or ch = "/" Then
            r = r & ch
        ElseIf c < &H80 Then
            r = r & "%" & Right$("0" & Hex$(c), 2)
        ElseIf c < &H800 Then
            r = r & "%" & Hex$(&HC0 Or (c \ 64)) & "%" & Hex$(&H80 Or (c And 63))
        Else
            r = r & "%" & Hex$(&HE0 Or (c \ 4096)) & "%" & Hex$(&H80 Or ((c \ 64) And 63)) & "%" & Hex$(&H80 Or (c And 63))
        End If
    Next i
    UrlPath = r
End Function

' file:///... address of a path (used when the folder cannot be served under its own host name).
Private Function FileUrl(ByVal p As String) As String
    Dim buf As String, n As Long
    On Error Resume Next
    buf = String$(4200, vbNullChar)
    n = 4190
    If UrlCreateFromPathW(StrPtr(p), StrPtr(buf), n, 0) = 0 And n > 0 Then
        FileUrl = Left$(buf, n)
    Else
        FileUrl = "file:///" & Replace(p, "\", "/")
    End If
End Function

Private Function HostName(ByVal n As Long) As String
    HostName = "p" & n & "-" & LCase$(mDocId) & XH_HOST_TLD
End Function

' Makes the view of page n and begins to load the page (the view stays invisible until the page has loaded).
Private Sub StartPage(ByVal n As Long)
    Dim d As String, url As String
    On Error GoTo Fail
    mState(n) = -1
    If mKind(n) <> "url" Then
        d = EnsureFolder(n)
        If Len(d) = 0 Then
            LogIt "no-files " & n
            Exit Sub
        End If
    End If
    ' The view takes a moment to come (seconds on a slow PC), and Excel answers others meanwhile - the tool that
    ' builds the workbook asks for the state, the person clicks the picture. Until the view has come or has
    ' not, the page is one that loads, not one that failed.
    mState(n) = 1
    If Not WvCreate(n, mBox(n), mBg(n)) Then
        mState(n) = -1
        LogIt "view-fail " & n & " " & WvWhy
        Exit Sub
    End If
    mState(n) = -1
    If mStopAsked Then Exit Sub
    WvInject n, READY_JS1 & READY_JS2 & READY_JS3
    DropWatches n
    If mKind(n) = "url" Then
        ' a page from the web: it may go where it likes, and it gets no cells
        url = mEntry(n)
        WvLock n, ""
    Else
        If WvMapFolder(n, HostName(n), d) Then
            ' the folder is served under a name of its own: a secure address, as on a web server
            url = "https://" & HostName(n) & "/" & UrlPath(mEntry(n))
            WvLock n, "https://" & HostName(n) & "/"
        Else
            url = FileUrl(d & "\" & Replace(mEntry(n), "/", "\"))
            WvLock n, "file://"
        End If
        ' the page's own files get the "xl" object: the cells of this workbook
        If Len(BridgeJs()) > 0 Then WvInject n, BridgeJs()
    End If
    mErr(n) = ""
    mZoomF(n) = 0
    mState(n) = 1
    mSince(n) = Timer
    WvGo n, url
    LogIt "go " & n & " " & url
    Exit Sub
Fail:
    LogIt "start-fail " & n & " " & Err.Number & " " & Err.Description
End Sub

' Zoom of the view: a page with a canvas width always gets a window of exactly that many CSS px, whatever the
' zoom of the sheet and the scaling of the screen; a page without one follows the zoom of the sheet.
Private Sub FitZoom(ByVal n As Long, ByVal w As Long, ByVal sheetZoom As Double)
    Dim dpi As Long, dip As Double, z As Double
    On Error Resume Next
    If mCw(n) > 0 Then
        dpi = GetDpiForWindow(mBox(n))
        If Err.Number <> 0 Or dpi < 48 Then dpi = 96
        Err.Clear
        dip = -Int(-(CDbl(w) * 96# / dpi))
        z = dip / mCw(n)
    Else
        z = sheetZoom
    End If
    If z < 0.05 Then z = 0.05
    If Abs(z - mZoomF(n)) > 0.0004 Then
        mZoomF(n) = z
        WvZoom n, z
    End If
End Sub

' Puts page n over its picture (x, y, w, h in pixels of the sheet window; clip = the part that shows cells).
' True when something moved.
Private Function PlacePage(ByVal n As Long, ByVal x As Long, ByVal y As Long, ByVal w As Long, ByVal h As Long, ByRef clip As RECT_T, ByVal sheetZoom As Double) As Boolean
    Dim vx As Long, vy As Long, vr As Long, vb As Long, vw As Long, vh As Long
    Dim boxMoved As Boolean, inner As Boolean
    vx = x
    If clip.Left > vx Then vx = clip.Left
    vy = y
    If clip.Top > vy Then vy = clip.Top
    vr = x + w
    If clip.Right < vr Then vr = clip.Right
    vb = y + h
    If clip.Bottom < vb Then vb = clip.Bottom
    vw = vr - vx
    vh = vb - vy
    If vw < 8 Or vh < 8 Or w < 24 Or h < 24 Then
        HidePage n
        Exit Function
    End If
    If mState(n) < 0 Then Exit Function
    If mBox(n) <> 0 Then
        If IsWindow(mBox(n)) = 0 Then
            ' the container went with its parent window: the view is gone too
            WvDrop n
            DropWatches n
            mBox(n) = 0
            mState(n) = 0
            mShown(n) = False
            mWarm(n) = False
        End If
    End If
    If mBox(n) = 0 Then
        mBox(n) = MakeBox(mHost)
        If mBox(n) = 0 Then
            mState(n) = -1
            LogIt "no-box " & n
            Exit Function
        End If
        mVw(n) = -1
        mFw(n) = -1
    End If
    boxMoved = (vx <> mVx(n) Or vy <> mVy(n) Or vw <> mVw(n) Or vh <> mVh(n))
    inner = ((x - vx) <> (mFx(n) - mVx(n))) Or ((y - vy) <> (mFy(n) - mVy(n))) Or (w <> mFw(n)) Or (h <> mFh(n))
    ' 4 = keep the z order, 16 = do not activate
    If boxMoved Then SetWindowPos mBox(n), 0, vx, vy, vw, vh, &H4& Or &H10&
    mVx(n) = vx
    mVy(n) = vy
    mVw(n) = vw
    mVh(n) = vh
    mFx(n) = x
    mFy(n) = y
    mFw(n) = w
    mFh(n) = h
    If mState(n) = 0 Then
        StartPage n
        If mStopAsked Then Exit Function
        If mState(n) <> 1 Then Exit Function
        inner = True
    End If
    If inner Then WvBounds n, x - vx, y - vy, w, h
    FitZoom n, w, sheetZoom
    If boxMoved Or inner Then WvMoved n
    If Not mShown(n) Then
        If mState(n) = 2 Or Since(mSince(n)) > 4 Then
            If Not mWarm(n) Then
                ' first the view draws itself while its container is still hidden; a moment later the
                ' container appears with the finished picture (no flash of an empty box)
                WvVisible n, True
                mWarm(n) = True
                mWarmAt(n) = Timer
                ' cells that changed while the page was out of sight reach it now
                If mPgDirty(n) Then mDirty = True
            ElseIf Since(mWarmAt(n)) >= 0.12 Then
                ' 8 = show without activating
                ShowWindow mBox(n), 8
                mShown(n) = True
                mWarm(n) = False
                LogIt "show " & n & " @" & vx & "," & vy & " " & vw & "x" & vh & " of " & w & "x" & h & " zoom " & Format$(mZoomF(n), "0.000")
            End If
            PlacePage = True
        End If
    End If
    If boxMoved Or inner Then PlacePage = True
End Function

' The quick look of most beats of the timer: is every page still exactly where the last full look put it, in
' the same window, on the same sheet? (Then nothing scrolled, zoomed or was resized.)
Private Function StillThere() As Boolean
    Dim k As Long, n As Long, a As POINT_T, b As POINT_T, rc As RECT_T, shp As Shape, pn As Pane
    Dim sl As Double, st As Double, sw As Double, sh As Double
    On Error GoTo Fail
    If Not mUp Then Exit Function
    If IsWindow(mHost) = 0 Then Exit Function
    GetClientRect mHost, rc
    If rc.Right <> mFastRc.Right Or rc.Bottom <> mFastRc.Bottom Then Exit Function
    If Not mFastWin.Visible Then Exit Function
    If mFastWin.ActiveSheet.Name <> mAreaSheet Then Exit Function
    For k = 1 To mAreaN
        n = mAreaPage(k)
        If Not mShown(n) Then Exit Function
        If mState(n) <> 2 Then Exit Function
        Set shp = mAreaShp(k)
        Set pn = mAreaPane(k)
        sl = shp.Left
        st = shp.Top
        sw = shp.Width
        sh = shp.Height
        a.x = pn.PointsToScreenPixelsX(sl)
        a.y = pn.PointsToScreenPixelsY(st)
        b.x = pn.PointsToScreenPixelsX(sl + sw)
        b.y = pn.PointsToScreenPixelsY(st + sh)
        ScreenToClient mHost, a
        ScreenToClient mHost, b
        If a.x <> mFx(n) Or a.y <> mFy(n) Or (b.x - a.x) <> mFw(n) Or (b.y - a.y) <> mFh(n) Then Exit Function
    Next k
    StillThere = True
    Exit Function
Fail:
End Function

' Brings the views in line with what the sheet window shows now. Called by events and by the timer.
Public Sub XhSync(ByVal why As String)
    Dim win As Window, ws As Object, h7 As LongPtr, k As Long, n As Long, i As Long
    Dim shp As Shape, x As Long, y As Long, w As Long, h As Long, onSheet() As Boolean, moved As Boolean, z As Double
    Dim clips(1 To 4) As RECT_T, got(1 To 4) As Boolean, p As Long, t0 As Double, isTick As Boolean
    Dim settled As Boolean
    If mBusy Then Exit Sub
    mBusy = True
    mStopAsked = False
    On Error GoTo Fail
    isTick = (why = "tick")
    If isTick Then t0 = NowMs()
    If mPaused Then GoTo Done
    If Not LoadData() Then GoTo Done
    mResume = False
    If isTick And mFastOk Then
        ' most beats of the timer: nothing scrolled, zoomed or resized since the last full look - a quick
        ' look is enough (a full one follows after a short while in any case)
        If t0 - mFastAt < 700 Then
            If StillThere() Then
                FeedPages
                PicLook
                StartTick
                GoTo Done
            End If
        End If
    End If
    mFastOk = False
    Set win = OwnWindow()
    If win Is Nothing Then
        HideAll
        StopTick
        GoTo Done
    End If
    Set ws = win.ActiveSheet
    If ws Is Nothing Then
        HideAll
        StopTick
        GoTo Done
    End If
    If TypeName(ws) <> "Worksheet" Then
        HideAll
        StopTick
        GoTo Done
    End If
    If why <> "tick" Or ws.Name <> mAreaSheet Or Since(mScanAt) > 2.5 Then ScanAreas ws
    If mAreaN = 0 Then
        HideAll
        StopTick
        GoTo Done
    End If
    If Not EngineUp() Then
        StopTick
        GoTo Done
    End If
    If mStopAsked Then GoTo Done
    If why <> "tick" Then
        ' without a workbook name: the key works on the workbook in front, also after "Save As"
        Application.OnKey "^+h", "XlHtml_Toggle"
        mKeySet = True
    End If
    h7 = Excel7Of(win)
    If h7 = 0 Then
        HideAll
        GoTo Done
    End If
    If h7 <> mHost Then
        DropBoxes
        SweepBoxes h7
        mHost = h7
        mTop = win.hWnd
    End If
    z = CDbl(win.Zoom) / 100#
    ReDim onSheet(1 To mCount)
    settled = True
    For k = 1 To mAreaN
        n = mAreaPage(k)
        Set shp = Nothing
        On Error Resume Next
        Set shp = ws.Shapes(mAreaName(k))
        On Error GoTo Fail
        If shp Is Nothing Then
            settled = False
        Else
            p = PaneOf(win, shp)
            If Not got(p) Then
                GetClip win, h7, p, clips(p)
                got(p) = True
            End If
            If AreaRect(win, h7, shp, p, x, y, w, h) Then
                onSheet(n) = True
                If PlacePage(n, x, y, w, h, clips(p), z) Then moved = True
                If mStopAsked Then GoTo Done
                Set mAreaShp(k) = shp
                Set mAreaPane(k) = win.Panes(p)
                If Not (mShown(n) And mState(n) = 2) Then settled = False
            Else
                settled = False
            End If
        End If
    Next k
    For i = 1 To mCount
        If Not onSheet(i) Then HidePage i
    Next i
    If moved Then
        mMoved = True
        mMovedAt = Timer
    ElseIf settled Then
        ' every page is in place and has loaded: until something moves, the quick look will do
        GetClientRect h7, mFastRc
        Set mFastWin = win
        mFastAt = NowMs()
        mFastOk = True
    End If
    FeedPages
    PicLook
    StartTick
Done:
    mBusy = False
    If isTick Then PfAdd 0, t0
    If mStopAsked Then XhDown
    Exit Sub
Fail:
    If why <> "tick" Then LogIt "sync-err " & why & " " & Err.Number & " " & Err.Description
    mBusy = False
    If mStopAsked Then XhDown
End Sub

' Messages of the pages and of the engine (modXlWv2 hands them over outside the engine's own handlers).
Public Sub XlWvMsg(ByVal page As Long, ByVal c As String, ByVal a As String)
    Dim la As String
    On Error Resume Next
    If Not mUp Then Exit Sub
    If page < 1 Or page > mCount Then Exit Sub
    If c = "ready" Then
        If mState(page) = 1 Then
            mState(page) = 2
            LogIt "ready " & page & " (" & Format$(Since(mSince(page)), "0.00") & " s, window " & a & " px wide)"
            ' the zoom is set once more now that the page is there
            If mZoomF(page) > 0 Then WvZoom page, mZoomF(page)
            XhSync "ready"
        End If
    ElseIf c = "err" Then
        If Len(mErr(page)) < 600 Then mErr(page) = mErr(page) & Left$(a, 240) & " | "
    ElseIf c = "open" Then
        ' a link that asks for a new window, or one that leads out of the page's own files
        la = LCase$(a)
        If InStr(1, la, XH_HOST_TLD & "/", vbBinaryCompare) > 0 And Left$(la, 8) = "https://" And InStr(9, la, "/", vbBinaryCompare) > InStr(1, la, XH_HOST_TLD, vbBinaryCompare) Then
            ' another file of the same page: it opens in the view itself
            WvGo page, a
        ElseIf Left$(la, 7) = "http://" Or Left$(la, 8) = "https://" Or Left$(la, 7) = "mailto:" Then
            If Environ$("XLHTML_NOOPEN") = "1" Then
                ' the build tool and the tests: no browser window on the person's screen
                LogIt "open (not opened) " & Left$(a, 200)
            Else
                ShellExecuteW 0, StrPtr("open"), StrPtr(a), 0, 0, 1
            End If
        End If
    ElseIf c = "snap" Then
        ' the drawing of a page (for its still picture) has arrived
        PicArrived page, a = "1"
    ElseIf Left$(c, 2) = "xl" Then
        BridgeMsg page, c, a
    End If
End Sub

' =========================================================================== Windows: the cells and the pages

' The script that gives a page its "xl" object (the build tool keeps it in row 2 of the data sheet).
Private Function BridgeJs() As String
    Dim ws As Worksheet, c As Long, part As String, s As String
    On Error Resume Next
    If Not mBridgeRead Then
        mBridgeRead = True
        Set ws = DataSheet()
        If Not ws Is Nothing Then
            If CStr(ws.Cells(2, 1).Value) = "asset" And CStr(ws.Cells(2, 2).Value) = "bridge" Then
                For c = 3 To 60
                    part = CStr(ws.Cells(2, c).Value)
                    If Len(part) = 0 Then Exit For
                    s = s & part
                Next c
            End If
        End If
        mBridgeJs = s
    End If
    BridgeJs = mBridgeJs
End Function

Private Sub Answer(ByVal n As Long, ByVal kind As String, ByVal id As String, ByVal body As String)
    WvPost n, kind & vbTab & id & vbTab & body
End Sub

' What a page asks of the cells: c is the request, a its parts (separated by tabs; the first is the number
' the answer carries). Only documents of the page's own files get this far (modXlWv2.MsgIn).
Private Sub BridgeMsg(ByVal n As Long, ByVal c As String, ByVal a As String)
    Dim p() As String, id As String, rng As Range, rng2 As Range, msg As String, where As String, mode As String
    Dim t0 As Double, ok As Boolean, keys As String
    On Error GoTo Fail
    If mKind(n) = "url" Then Exit Sub
    Select Case c
        Case "xli"
            ' a new document in the view: what the one before it watched is over
            DropWatches n
        Case "xlg"
            p = Split(a, vbTab, 3)
            If UBound(p) < 2 Then Exit Sub
            id = p(0)
            mode = NormMode(p(1))
            Set rng = ModeRange(p(2), n, mode)
            If rng Is Nothing Then
                Answer n, "x", id, "no such cells: " & p(2)
            Else
                Answer n, "r", id, RangeCode(rng, mode)
            End If
        Case "xlw"
            p = Split(a, vbTab, 3)
            If UBound(p) < 2 Then Exit Sub
            AddWatch n, p(0), p(2), NormMode(p(1))
        Case "xlu"
            RemoveWatch n, a
        Case "xls"
            p = Split(a, vbTab, 3)
            If UBound(p) < 2 Then Exit Sub
            id = p(0)
            t0 = NowMs()
            mInWrite = True
            msg = WriteRange(n, p(1), p(2))
            mInWrite = False
            If Len(msg) = 0 Then
                Answer n, "r", id, "1" & mUS & "1" & mRS & "e"
                ' what depends on the new value (formulas) goes to the pages right away
                AfterWrite False
            Else
                Answer n, "x", id, msg
            End If
            PfAdd 2, t0
        Case "xla"
            ' rows for the end of a list: number, cells, values, (the headings the values belong to)
            p = Split(a, vbTab, 4)
            If UBound(p) < 2 Then Exit Sub
            id = p(0)
            If UBound(p) >= 3 Then keys = p(3)
            t0 = NowMs()
            mInWrite = True
            msg = AppendRows(n, p(1), p(2), keys, where)
            mInWrite = False
            If Len(msg) = 0 Then
                Answer n, "r", id, "1" & mUS & "1" & mRS & "s" & where
            Else
                Answer n, "x", id, msg
            End If
            AfterWrite True
            PfAdd 2, t0
        Case "xlk"
            ' Excel finds the value of one cell that brings a formula to a goal: number, formula cell, goal, cell
            p = Split(a, vbTab, 4)
            If UBound(p) < 3 Then Exit Sub
            id = p(0)
            Set rng = RangeOf(p(1), n)
            Set rng2 = RangeOf(p(3), n)
            If rng Is Nothing Or rng2 Is Nothing Then
                Answer n, "x", id, "no such cells: " & p(1) & ", " & p(3)
            Else
                mInWrite = True
                ok = rng.Cells(1, 1).GoalSeek(Val(p(2)), rng2.Cells(1, 1))
                mInWrite = False
                If ok Then msg = "b1" Else msg = "b0"
                Answer n, "r", id, "1" & mUS & "1" & mRS & msg
                AfterWrite True
            End If
        Case "xlo"
            ' the page wants to hear which cells are selected (or no longer)
            mSelOn(n) = (Left$(a, 1) = "1")
            CountSel
            If mSelOn(n) Then SendSelNow n
        Case "xlsel"
            Set rng = RangeOf(a, n)
            If Not rng Is Nothing Then Application.Goto rng
    End Select
    Exit Sub
Fail:
    msg = Err.Description
    If Err.Number = 50290 Or Err.Number = &H800AC472 Then msg = "busy (Excel cannot take a value right now)"
    On Error Resume Next
    mInWrite = False
    If Len(msg) = 0 Then msg = "that did not work"
    If Len(id) > 0 Then Answer n, "x", id, msg
End Sub

' How a page wants cells read: letters (see the watches above); "1" and "0" stand for "t" and "v".
Private Function NormMode(ByVal m As String) As String
    If m = "1" Then
        NormMode = "t"
    ElseIf m = "0" Or Len(m) = 0 Or Len(m) > 8 Then
        NormMode = "v"
    Else
        NormMode = LCase$(m)
    End If
End Function

' A page changed cells: the pages that are shown get what is different now, at once. Which cells that is,
' the events of Excel said while the cells were written (XhChanged). Where they cannot be relied on - events
' are switched off, rows were added to a list, Excel looked for a value - every watch is read (everything).
Private Sub AfterWrite(ByVal everything As Boolean)
    On Error Resume Next
    mSets = mSets + 1
    If everything Then
        MarkAll
    ElseIf Not Application.EnableEvents Then
        MarkAll
    End If
    If mDirty Then PushWatches 0
End Sub

' Every watch is to be read again.
Private Sub MarkAll()
    Dim k As Long
    On Error Resume Next
    For k = 1 To mWN
        mWDirty(k) = True
        mPgDirty(mWPage(k)) = True
        ' ... and its cells are found anew (a list may have grown)
        Set mWRng(k) = Nothing
        mWWhere(k) = ""
    Next k
    If mWN > 0 Then mDirty = True
End Sub

' Cells of a sheet changed (target), or the sheet was calculated (no target): the watches this can mean are
' marked, and only they are read again. True when a watch was marked that was not marked before.
' The cells of a watch are compared as plain numbers (kept by PushWatch): this runs with every change of a
' cell, and a question to Excel for every watch would be felt on a page that watches hundreds of cells.
Private Function MarkWatches(ByVal sh As Object, ByVal target As Range) As Boolean
    Dim k As Long, i As Long, na As Long, nm As String, a As Range, whole As Boolean, hit As Boolean
    Dim r1(1 To 8) As Long, c1(1 To 8) As Long, r2(1 To 8) As Long, c2(1 To 8) As Long
    Dim maxR As Long, maxC As Long, some As Boolean
    On Error GoTo Fail
    ' another workbook: what it changes in this one arrives as a calculation of a sheet of this one
    If Not sh.Parent Is ThisWorkbook Then Exit Function
    nm = sh.Name
    If Not target Is Nothing Then
        na = target.Areas.Count
        If na > 8 Then
            whole = True
        Else
            maxR = sh.Rows.Count
            maxC = sh.Columns.Count
            For i = 1 To na
                Set a = target.Areas(i)
                r1(i) = a.Row
                c1(i) = a.Column
                r2(i) = r1(i) + a.Rows.Count - 1
                c2(i) = c1(i) + a.Columns.Count - 1
                ' whole rows or whole columns: rows or columns were put in or taken out, and everything on
                ' the sheet may be somewhere else now
                If c1(i) = 1 And c2(i) >= maxC Then whole = True
                If r1(i) = 1 And r2(i) >= maxR Then whole = True
            Next i
        End If
    End If
    For k = 1 To mWN
        hit = False
        If Len(mWSh(k)) = 0 Then
            ' cells that are not known yet (a name that does not exist, a read that failed)
            hit = True
        ElseIf mWSh(k) = nm Then
            If target Is Nothing Then
                hit = mWForm(k)
            Else
                If whole Then
                    hit = True
                Else
                    For i = 1 To na
                        If r1(i) <= mWR2(k) Then
                            If r2(i) >= mWR1(k) Then
                                If c1(i) <= mWC2(k) Then
                                    If c2(i) >= mWC1(k) Then
                                        hit = True
                                        Exit For
                                    End If
                                End If
                            End If
                        End If
                    Next i
                End If
                If hit Then
                    ' these very cells changed: a formula may be a value now, a list longer, the cells
                    ' somewhere else - they are found anew
                    Set mWRng(k) = Nothing
                    mWWhere(k) = ""
                End If
            End If
        End If
        If hit Then
            If Not mWDirty(k) Then
                mWDirty(k) = True
                mPgDirty(mWPage(k)) = True
                some = True
            End If
        End If
    Next k
    If some Then mDirty = True
    MarkWatches = some
    Exit Function
Fail:
    ' what changed cannot be told: everything is read
    MarkAll
    MarkWatches = True
End Function

Private Sub CountSel()
    Dim i As Long
    mSelN = 0
    For i = 1 To mCount
        If mSelOn(i) Then mSelN = mSelN + 1
    Next i
End Sub

' Tells page n which cells are selected: sheet, address, first row, first column, rows, columns, and whether
' that is the sheet the page sits on.
Private Sub SendSel(ByVal n As Long, ByVal sh As Object, ByVal target As Range)
    Dim here As String, a As Range, ws As Worksheet
    On Error Resume Next
    If sh.Name = XH_SHEET Then Exit Sub
    Set a = target.Areas(1)
    If a Is Nothing Then Exit Sub
    Set ws = SheetOfPage(n)
    here = "0"
    If Not ws Is Nothing Then
        If ws.Name = sh.Name Then here = "1"
    End If
    WvPost n, "s" & vbTab & "0" & vbTab & CleanText(sh.Name) & mUS & a.Address(False, False) & mUS & a.Row & mUS & a.Column & mUS & a.Rows.Count & mUS & a.Columns.Count & mUS & here
End Sub

Private Sub SendSelNow(ByVal n As Long)
    Dim sel As Object
    On Error Resume Next
    If Not ActiveWorkbook Is ThisWorkbook Then Exit Sub
    Set sel = Selection
    If TypeName(sel) <> "Range" Then Exit Sub
    SendSel n, ActiveSheet, sel
End Sub

' A value a page sends, as the value of a cell. A text stays a text: nothing a page sends is ever taken as a
' formula (a text that begins like one is written with the apostrophe that marks a text).
Private Function CellValue(ByVal code As String) As Variant
    Dim s As String, ch As String
    s = Mid$(code, 2)
    Select Case Left$(code, 1)
        Case "n"
            CellValue = Val(s)
        Case "b"
            CellValue = (s = "1")
        Case "d"
            CellValue = DateSerial(CInt(Mid$(s, 1, 4)), CInt(Mid$(s, 6, 2)), CInt(Mid$(s, 9, 2))) + TimeSerial(CInt(Mid$(s, 12, 2)), CInt(Mid$(s, 15, 2)), CInt(Mid$(s, 18, 2)))
        Case "s", "x"
            If Len(s) > 0 Then
                ch = Left$(s, 1)
                If ch = "=" Or ch = "@" Or ch = "'" Then
                    s = "'" & s
                ElseIf (ch = "+" Or ch = "-") And Not IsNumeric(s) Then
                    s = "'" & s
                End If
            End If
            CellValue = s
        Case Else
            CellValue = Empty
    End Select
End Function

' Puts the values a page sends into the cells. "" when done, otherwise why not ("busy ..." = Excel cannot take
' a value at this moment, the page tries again).
Private Function WriteRange(ByVal n As Long, ByVal addr As String, ByVal payload As String) As String
    Dim rng As Range, allRows() As String, dims() As String, oneRow() As String
    Dim nr As Long, nc As Long, r As Long, c As Long, v() As Variant
    On Error GoTo Fail
    Set rng = RangeOf(addr, n)
    If rng Is Nothing Then
        WriteRange = "no such cells: " & addr
        Exit Function
    End If
    allRows = Split(payload, mRS)
    If UBound(allRows) < 1 Then GoTo Bad
    dims = Split(allRows(0), mUS)
    If UBound(dims) < 1 Then GoTo Bad
    nr = CLng(Val(dims(0)))
    nc = CLng(Val(dims(1)))
    If nr < 1 Or nc < 1 Or UBound(allRows) < nr Then GoTo Bad
    If CDbl(nr) * CDbl(nc) > 20000# Or rng.Cells.CountLarge > 20000 Then
        WriteRange = "too many cells at once (20000 at most)"
        Exit Function
    End If
    If nr = 1 And nc = 1 Then
        ' one value: every cell of the address gets it
        rng.Value = CellValue(allRows(1))
        Exit Function
    End If
    ' several values for one cell: they go to the cells from that cell on
    If rng.Cells.CountLarge = 1 Then Set rng = rng.Resize(nr, nc)
    If rng.Rows.Count <> nr Or rng.Columns.Count <> nc Then
        WriteRange = "the values (" & nr & " x " & nc & ") do not fit the cells (" & rng.Rows.Count & " x " & rng.Columns.Count & ")"
        Exit Function
    End If
    ReDim v(1 To nr, 1 To nc)
    For r = 1 To nr
        oneRow = Split(allRows(r), mUS)
        For c = 1 To nc
            If c - 1 <= UBound(oneRow) Then v(r, c) = CellValue(oneRow(c - 1))
        Next c
    Next r
    rng.Value = v
    Exit Function
Bad:
    WriteRange = "bad values"
    Exit Function
Fail:
    ' 50290 and 800AC472: Excel is in the middle of something (a cell is being typed into, a dialog is open)
    If Err.Number = 50290 Or Err.Number = &H800AC472 Then
        WriteRange = "busy (Excel cannot take a value right now)"
    ElseIf Not Application.Ready Then
        WriteRange = "busy (Excel cannot take a value right now)"
    ElseIf Len(Err.Description) > 0 Then
        WriteRange = Err.Description
    Else
        WriteRange = "the cells could not be written (" & Err.Number & ")"
    End If
End Function

' Adds rows at the end of a list: of a table (the table grows by them), or below the block of filled cells
' the address is in. keys: the headings the values of a row belong to (in the order of the values); without
' keys the values go to the columns from the first on. A value "u" leaves its cell as it is (a column a table
' fills by itself). "" when done (where: the cells of the new rows), otherwise why not.
Private Function AppendRows(ByVal n As Long, ByVal addr As String, ByVal payload As String, ByVal keys As String, ByRef where As String) As String
    Dim rng As Range, lo As ListObject, listRng As Range, target As Range, first As Range, lr As ListRow
    Dim allRows() As String, dims() As String, oneRow() As String, key() As String, col() As Long, v() As Variant
    Dim nr As Long, nc As Long, r As Long, c As Long, i As Long, wid As Long, found As Boolean, whole As Boolean
    On Error GoTo Fail
    Set rng = RangeOf(addr, n)
    If rng Is Nothing Then
        AppendRows = "no such cells: " & addr
        Exit Function
    End If
    allRows = Split(payload, mRS)
    If UBound(allRows) < 1 Then GoTo Bad
    dims = Split(allRows(0), mUS)
    If UBound(dims) < 1 Then GoTo Bad
    nr = CLng(Val(dims(0)))
    nc = CLng(Val(dims(1)))
    If nr < 1 Or nc < 1 Or UBound(allRows) < nr Then GoTo Bad
    If nr > 2000 Or nc > 500 Then
        AppendRows = "too many rows at once (2000 at most)"
        Exit Function
    End If
    Set lo = rng.Cells(1, 1).ListObject
    Set listRng = ListOf(rng.Cells(1, 1))
    wid = listRng.Columns.Count
    ReDim col(1 To nc)
    If Len(keys) > 0 Then
        key = Split(keys, mUS)
        If UBound(key) + 1 <> nc Then GoTo Bad
        For c = 1 To nc
            found = False
            For i = 1 To wid
                If StrComp(Trim$(CStr(listRng.Cells(1, i).Value)), Trim$(key(c - 1)), vbTextCompare) = 0 Then
                    col(c) = i
                    found = True
                    Exit For
                End If
            Next i
            If Not found Then
                AppendRows = "the list has no column: " & key(c - 1)
                Exit Function
            End If
        Next c
    Else
        If nc > wid And wid > 1 Then
            AppendRows = "the row has " & nc & " values, the list has " & wid & " columns"
            Exit Function
        End If
        If nc > wid Then wid = nc
        For c = 1 To nc
            col(c) = c
        Next c
    End If
    For r = 1 To nr
        If Not lo Is Nothing Then
            Set lr = lo.ListRows.Add
            Set target = lr.Range
        ElseIf listRng.Cells.CountLarge = 1 And IsEmpty(listRng.Cells(1, 1).Value) Then
            ' nothing there yet: the list begins at the cell itself
            Set target = listRng
        Else
            Set target = listRng.Rows(listRng.Rows.Count).Offset(1, 0)
        End If
        oneRow = Split(allRows(r), mUS)
        whole = (Len(keys) = 0)
        If whole Then
            For c = 1 To nc
                If c - 1 > UBound(oneRow) Then
                    whole = False
                ElseIf Left$(oneRow(c - 1), 1) = "u" Then
                    whole = False
                End If
            Next c
        End If
        If whole Then
            ReDim v(1 To 1, 1 To nc)
            For c = 1 To nc
                v(1, c) = CellValue(oneRow(c - 1))
            Next c
            target.Cells(1, 1).Resize(1, nc).Value = v
        Else
            For c = 1 To nc
                If c - 1 <= UBound(oneRow) Then
                    If Left$(oneRow(c - 1), 1) <> "u" Then target.Cells(1, col(c)).Value = CellValue(oneRow(c - 1))
                End If
            Next c
        End If
        If first Is Nothing Then Set first = target
        If lo Is Nothing Then Set listRng = listRng.Worksheet.Range(listRng.Cells(1, 1), target.Cells(1, wid))
    Next r
    where = first.Resize(nr).Address(False, False)
    Exit Function
Bad:
    AppendRows = "bad values"
    Exit Function
Fail:
    If Err.Number = 50290 Or Err.Number = &H800AC472 Then
        AppendRows = "busy (Excel cannot take a value right now)"
    ElseIf Not Application.Ready Then
        AppendRows = "busy (Excel cannot take a value right now)"
    ElseIf Len(Err.Description) > 0 Then
        AppendRows = Err.Description
    Else
        AppendRows = "the row could not be added (" & Err.Number & ")"
    End If
End Function

Private Sub CountFilt()
    Dim k As Long
    mFiltN = 0
    For k = 1 To mWN
        If mWFilt(k) Then mFiltN = mFiltN + 1
    Next k
End Sub

Private Sub AddWatch(ByVal n As Long, ByVal id As String, ByVal addr As String, ByVal mode As String)
    Dim room As Long
    If mWN >= 4000 Then Exit Sub
    If mWN = 0 Then
        room = 64
    ElseIf mWN >= UBound(mWPage) Then
        room = mWN * 2
    End If
    If room > 0 Then
        ReDim Preserve mWPage(1 To room)
        ReDim Preserve mWId(1 To room)
        ReDim Preserve mWAddr(1 To room)
        ReDim Preserve mWMode(1 To room)
        ReDim Preserve mWSig(1 To room)
        ReDim Preserve mWTxt(1 To room)
        ReDim Preserve mWVis(1 To room)
        ReDim Preserve mWFilt(1 To room)
        ReDim Preserve mWCells(1 To room)
        ReDim Preserve mWSh(1 To room)
        ReDim Preserve mWR1(1 To room)
        ReDim Preserve mWC1(1 To room)
        ReDim Preserve mWR2(1 To room)
        ReDim Preserve mWC2(1 To room)
        ReDim Preserve mWForm(1 To room)
        ReDim Preserve mWDirty(1 To room)
        ReDim Preserve mWRng(1 To room)
        ReDim Preserve mWWhere(1 To room)
        ReDim Preserve mWOne(1 To room)
        ReDim Preserve mWAllV(1 To room)
        ReDim Preserve mWAllT(1 To room)
        ReDim Preserve mWPlain(1 To room)
    End If
    mWN = mWN + 1
    mWPage(mWN) = n
    mWId(mWN) = id
    mWAddr(mWN) = addr
    mWMode(mWN) = mode
    mWSig(mWN) = vbNullChar
    mWTxt(mWN) = vbNullChar
    mWVis(mWN) = vbNullChar
    mWFilt(mWN) = (InStr(1, mode, "f", vbBinaryCompare) > 0)
    mWCells(mWN) = 0
    mWSh(mWN) = ""
    mWR1(mWN) = 0
    mWC1(mWN) = 0
    mWR2(mWN) = 0
    mWC2(mWN) = 0
    mWForm(mWN) = True
    mWDirty(mWN) = False
    Set mWRng(mWN) = Nothing
    mWWhere(mWN) = ""
    mWOne(mWN) = False
    mWAllV(mWN) = ""
    mWAllT(mWN) = ""
    mWPlain(mWN) = PlainCells(addr) And (InStr(1, mode, "r", vbBinaryCompare) = 0)
    CountFilt
    ' the page gets what the cells hold now
    PushWatch mWN, 2
    ' (a large watch that was just read is not looked at again right away)
    If mWCells(mWN) > XH_BIG Then mBigPollAt = NowMs()
End Sub

Private Sub MoveWatch(ByVal src As Long, ByVal dst As Long)
    If src = dst Then Exit Sub
    mWPage(dst) = mWPage(src)
    mWId(dst) = mWId(src)
    mWAddr(dst) = mWAddr(src)
    mWMode(dst) = mWMode(src)
    mWSig(dst) = mWSig(src)
    mWTxt(dst) = mWTxt(src)
    mWVis(dst) = mWVis(src)
    mWFilt(dst) = mWFilt(src)
    mWCells(dst) = mWCells(src)
    mWSh(dst) = mWSh(src)
    mWR1(dst) = mWR1(src)
    mWC1(dst) = mWC1(src)
    mWR2(dst) = mWR2(src)
    mWC2(dst) = mWC2(src)
    mWForm(dst) = mWForm(src)
    mWDirty(dst) = mWDirty(src)
    Set mWRng(dst) = mWRng(src)
    mWWhere(dst) = mWWhere(src)
    mWOne(dst) = mWOne(src)
    mWAllV(dst) = mWAllV(src)
    mWAllT(dst) = mWAllT(src)
    mWPlain(dst) = mWPlain(src)
End Sub

Private Sub RemoveWatch(ByVal n As Long, ByVal id As String)
    Dim k As Long
    For k = 1 To mWN
        If mWPage(k) = n And mWId(k) = id Then
            MoveWatch mWN, k
            Set mWRng(mWN) = Nothing
            mWN = mWN - 1
            CountFilt
            Exit Sub
        End If
    Next k
End Sub

' What page n watches is over (its view is gone, or it shows a new document).
Private Sub DropWatches(ByVal n As Long)
    Dim k As Long, j As Long
    For k = 1 To mWN
        If mWPage(k) <> n Then
            j = j + 1
            MoveWatch k, j
        End If
    Next k
    For k = j + 1 To mWN
        Set mWRng(k) = Nothing
    Next k
    mWN = j
    CountFilt
    If n >= 1 And n <= mCount Then mSelOn(n) = False
    CountSel
End Sub

' True when an address names plain cells ("B5", "Sheet2!A1:C9"), not a name, a table or whole columns.
Private Function PlainCells(ByVal addr As String) As Boolean
    Dim s As String, i As Long, ch As Long, letters As Long, digits As Long, second As Boolean
    s = Trim$(addr)
    s = Mid$(s, InStrRev(s, "!") + 1)
    If Len(s) = 0 Or Len(s) > 40 Then Exit Function
    For i = 1 To Len(s)
        ch = AscW(Mid$(s, i, 1))
        Select Case ch
            Case 36
                ' "$" before the letters or the digits
            Case 65 To 90, 97 To 122
                If digits > 0 Then Exit Function
                letters = letters + 1
                If letters > 3 Then Exit Function
            Case 48 To 57
                If letters = 0 Then Exit Function
                digits = digits + 1
                If digits > 7 Then Exit Function
            Case 58
                If letters = 0 Or digits = 0 Or second Then Exit Function
                second = True
                letters = 0
                digits = 0
            Case Else
                Exit Function
        End Select
    Next i
    PlainCells = (letters > 0 And digits > 0)
End Function

' Notes where the cells of watch k are, for the events that tell of changed cells (MarkWatches), how many
' they are and whether they may hold formulas. (An error here goes to the caller.)
Private Sub WatchPlace(ByVal k As Long, ByVal rng As Range)
    Dim wide As Long, r0 As Long, c0 As Long, nr As Long, nc As Long, cnt As Double, hf As Variant
    If InStr(1, mWMode(k), "r", vbBinaryCompare) > 0 Then wide = 1
    r0 = rng.Row
    c0 = rng.Column
    nr = rng.Rows.Count
    nc = rng.Columns.Count
    cnt = CDbl(nr) * CDbl(nc)
    ' a whole list also counts the cells right around it (a row added below belongs to the list), other cells
    ' of more than one row the row below them (a table grows when something is typed under it)
    mWR1(k) = r0 - wide
    mWC1(k) = c0 - wide
    mWR2(k) = r0 + nr - 1 + wide
    mWC2(k) = c0 + nc - 1 + wide
    If wide = 0 And nr > 1 Then mWR2(k) = mWR2(k) + 1
    If cnt > 20000# Then
        mWCells(k) = 20001
    Else
        mWCells(k) = CLng(cnt)
    End If
    ' one cell, read the short way (OneCode)
    mWOne(k) = (cnt = 1#) And (mWMode(k) = "v" Or mWMode(k) = "t" Or mWMode(k) = "b")
    ' True when every cell holds a formula, False when none does, otherwise neither
    hf = rng.HasFormula
    mWForm(k) = True
    If VarType(hf) = vbBoolean Then mWForm(k) = CBool(hf)
    mWSh(k) = rng.Worksheet.Name
End Sub

' What a page gets for one cell: the same as ReadCode gives, with two questions to Excel instead of twenty
' (pages often watch many single cells).
Private Function OneCode(ByVal rng As Range, ByVal mode As String, ByVal deep As Boolean, ByRef sig As String, ByRef txt As String) As String
    Dim head As String, vcode As String, tcode As String, same As Boolean
    head = "1" & mUS & "1" & mRS
    vcode = head & CellCode(rng.Value)
    If mode = "v" Then
        If vcode = sig Then Exit Function
        sig = vcode
        OneCode = vcode
        Exit Function
    End If
    If Not deep Then
        If vcode = sig Then Exit Function
    End If
    tcode = head & "s" & CleanText(ShownText(rng))
    same = (tcode = txt)
    If mode = "b" Then same = same And (vcode = sig)
    sig = vcode
    txt = tcode
    If same Then Exit Function
    If mode = "b" Then
        OneCode = vcode & mGS & tcode
    Else
        OneCode = tcode
    End If
End Function

' The cells of watch k go to its page when they are not what the page got last.
' level: 0 after a change (texts are read again only for rows whose values changed), 1 the look now and then
' (small watches read their texts again: a number format may have changed), 2 the first time.
Private Sub PushWatch(ByVal k As Long, ByVal level As Long)
    Dim rng As Range, code As String, n As Long, deep As Boolean, cnt As Double
    Dim where As String, fresh As Boolean
    On Error Resume Next
    n = mWPage(k)
    mWDirty(k) = False
    ' After a change the cells are those found the last time (finding them costs more than reading one); a
    ' change of those very cells (MarkWatches) and the look now and then find them anew. In that look, plain
    ' cells ("B5") are taken as found when their address is still what it was (rows put in above them move
    ' them), and found anew only every eighth time.
    If level = 0 Then
        Set rng = mWRng(k)
    ElseIf level = 1 Then
        If mWPlain(k) And ((k + mPollNo) And 7) <> 0 Then
            Set rng = mWRng(k)
            If Not rng Is Nothing Then
                where = rng.Address(True, True, 1, True)
                If where <> mWWhere(k) Or Len(where) = 0 Then Set rng = Nothing
            End If
        End If
    End If
    If rng Is Nothing Then
        Set rng = ModeRange(mWAddr(k), n, mWMode(k))
        fresh = True
    End If
    If rng Is Nothing Then
        mWSh(k) = ""
        mWWhere(k) = ""
        Set mWRng(k) = Nothing
        code = "1" & mUS & "1" & mRS & "x#REF!"
    Else
        If fresh Then
            Err.Clear
            ' the address with workbook and sheet: the same as the last time = the same cells
            where = rng.Address(True, True, 1, True)
            If Err.Number <> 0 Or where <> mWWhere(k) Or Len(where) = 0 Then
                Err.Clear
                WatchPlace k, rng
                If Err.Number = 0 Then
                    mWWhere(k) = where
                Else
                    mWWhere(k) = ""
                    mWSh(k) = ""
                End If
            End If
            Set mWRng(k) = rng
        End If
        cnt = mWCells(k)
        If cnt > 20000# Then code = "1" & mUS & "1" & mRS & "x#N/A"
    End If
    If Len(code) > 0 Then
        If code = mWSig(k) Then Exit Sub
        mWSig(k) = code
        mWTxt(k) = vbNullChar
    Else
        deep = (level = 2) Or (level = 1 And cnt <= 500#)
        mReads = mReads + 1
        mReadCells = mReadCells + cnt
        Err.Clear
        If mWOne(k) Then
            code = OneCode(rng, mWMode(k), deep, mWSig(k), mWTxt(k))
        Else
            code = ReadCode(rng, mWMode(k), True, deep, mWSig(k), mWTxt(k), mWAllV(k), mWAllT(k))
        End If
        If Err.Number <> 0 Then
            ' Excel is in the middle of something (a cell is being typed into): the next round, from scratch
            mRetry = True
            mWDirty(k) = True
            mPgDirty(n) = True
            Set mWRng(k) = Nothing
            mWSig(k) = vbNullChar
            mWTxt(k) = vbNullChar
            mWAllV(k) = ""
            mWAllT(k) = ""
            Exit Sub
        End If
        If mWFilt(k) Then mWVis(k) = mVisSig
        If Len(code) = 0 Then Exit Sub
    End If
    WvPost n, "c" & vbTab & mWId(k) & vbTab & code
    ' what the page shows is no longer what its still picture shows
    If level <> 2 Then PicMark n
End Sub

' A watch that follows a filter: did the rows that are shown change? (Excel has no event for a filter.)
Private Sub FilterLook(ByVal k As Long)
    Dim rng As Range, keep() As Boolean, sig As String, t0 As Double, bad As Boolean
    On Error Resume Next
    t0 = NowMs()
    ' the list as it was found the last time (when it grows, an event or the look now and then tells)
    Set rng = mWRng(k)
    If rng Is Nothing Then Set rng = ModeRange(mWAddr(k), mWPage(k), mWMode(k))
    If rng Is Nothing Then Exit Sub
    If rng.Rows.Count > 20000 Then Exit Sub
    ShownRows rng, keep, sig
    bad = (Err.Number <> 0)
    ' what the look itself costs (a large list with many hidden rows takes long): see FeedPages
    mFiltSpent = mFiltSpent + (NowMs() - t0)
    If bad Then Exit Sub
    If sig = mWVis(k) Then Exit Sub
    PushWatch k, 0
End Sub

' Passes cells on to the pages that are shown (a page out of sight - on another sheet - gets its cells when it
' is shown again). level: 0 after a change, the watches whose cells changed; 1 the look now and then at
' everything (for what changes without an event of Excel); 3 only the watches that follow a filter.
' Reading a large watch (thousands of cells) stops Excel for a moment one can feel. So it waits for a pause of
' the person - no key, no mouse for a third of a second - but not long: a changed one a second and a half at
' most, the look now and then some seconds.
Private Sub PushWatches(ByVal level As Long, Optional ByVal calcOnly As Boolean = False)
    Dim k As Long, n As Long, i As Long, t0 As Double, did As Boolean, onScreen() As Boolean
    Dim bigNow As Boolean, held As Boolean, quiet As Boolean, more As Boolean, big As Boolean
    Dim tb As Double, bigSpent As Double, lvl As Long, k0 As Long, cut As Boolean, part As Boolean
    On Error Resume Next
    If mPushing Or mWN = 0 Or Not mUp Then Exit Sub
    mPushing = True
    t0 = NowMs()
    mRetry = False
    ReDim onScreen(1 To mCount)
    For i = 1 To mCount
        onScreen(i) = (mShown(i) Or mWarm(i) Or mState(i) = 1)
    Next i
    quiet = (InputAgo() >= 300#)
    If level = 0 Then
        bigNow = quiet
        If Not bigNow Then
            If mHeldAt > 0 Then bigNow = (t0 - mHeldAt >= 1500# Or t0 < mHeldAt)
        End If
        ' changes that follow each other for a long time (a macro at work on a large list): reading the large
        ' watches takes a sixth of the time at most
        If bigNow Then
            If t0 - mBigAt < mBigCost * 5# And t0 >= mBigAt Then bigNow = False
        End If
        ' a calculation: the change of a cell that caused it is told next (XhChanged), and that is the moment
        If calcOnly Then bigNow = False
    ElseIf level = 1 Then
        If mPollMore And mPollNext > 1 And mPollNext <= mWN Then
            ' the round that was cut short goes on (see below)
            part = True
            bigNow = mPollBig
        Else
            mPollNext = 1
            If t0 - mBigPollAt > 15000# Or t0 < mBigPollAt Then
                bigNow = True
            ElseIf t0 - mBigPollAt > 4500# Then
                bigNow = quiet
            End If
            If bigNow Then mBigPollAt = t0
            mPollBig = bigNow
        End If
    End If
    k0 = 1
    If level = 1 Then k0 = mPollNext
    For k = k0 To mWN
        n = mWPage(k)
        If onScreen(n) Then
            big = (mWCells(k) > XH_BIG)
            lvl = -1
            Select Case level
                Case 0
                    If mWDirty(k) Then
                        If big And Not bigNow Then
                            held = True
                        Else
                            lvl = 0
                        End If
                    End If
                Case 3
                    If mWFilt(k) Then
                        FilterLook k
                        did = True
                    End If
                Case Else
                    If bigNow Or Not big Then lvl = 1
            End Select
            If lvl >= 0 Then
                If big Then tb = NowMs()
                PushWatch k, lvl
                If big Then bigSpent = bigSpent + (NowMs() - tb)
                did = True
                ' The look now and then at many cells does not hold Excel for the whole round (1000 single
                ' cells: 24 ms, once a second, felt while scrolling): after a few milliseconds it stops and
                ' goes on with the next beat of the timer (FeedPages).
                If level = 1 And k < mWN Then
                    If big Or (k And 7) = 0 Then
                        If NowMs() - t0 > XH_SLICE Then
                            cut = True
                            mPollNext = k + 1
                            Exit For
                        End If
                    End If
                End If
            End If
        End If
    Next k
    If level = 1 Then
        mPollMore = cut
        If Not cut Then mPollNext = 1
    End If
    If bigSpent > 0 Then
        mBigCost = bigSpent
        mBigAt = NowMs()
    End If
    If level = 0 Then
        If Not held Then
            mHeldAt = 0
        ElseIf mHeldAt = 0 Then
            mHeldAt = t0
        End If
    End If
    If level <> 3 Then
        ' what is still to be read: a watch that waits, one Excel could not be asked about just now, and those
        ' of pages out of sight
        For i = 1 To mCount
            mPgDirty(i) = False
        Next i
        For k = 1 To mWN
            If mWDirty(k) Then
                n = mWPage(k)
                mPgDirty(n) = True
                If onScreen(n) Then more = True
            End If
        Next k
        mDirty = more
        If Not more Then mHeldAt = 0
    End If
    If did Then
        ' (a round in parts is spread out already: it does not make a change of a cell wait)
        If Not (cut Or part) Then
            mPushAt = NowMs()
            ' (the large watches keep their own distance, see above)
            mPushCost = mPushAt - t0 - bigSpent
        End If
        PfAdd 1, t0
    End If
    mCalcPush = (did And calcOnly)
    mPushing = False
End Sub

' Called with every beat of the timer. The pages hear of changed cells at once (XhChanged); here comes what
' was left over, and a look now and then for what changes without an event of Excel: a filter (a few times a
' second), a number format or a sort (about once a second).
Private Sub FeedPages()
    Dim t As Double, hold As Boolean
    On Error Resume Next
    If mWN = 0 Then Exit Sub
    t = NowMs()
    If t - mPollAt > 1200# Or t < mPollAt Then
        mPollAt = t
        If Not mPollMore Then mPollNo = (mPollNo + 1) And 1023
        PushWatches 1
    ElseIf mDirty Then
        PushWatches 0
    ElseIf mPollMore Then
        ' the rest of a round that takes more than one beat
        PushWatches 1
    ElseIf mFiltN > 0 Then
        If t - mFiltAt > 350# Or t < mFiltAt Then
            ' a look that takes long (a large list with many rows hidden) waits for a pause of the person, two
            ' seconds at most
            hold = False
            If mFiltCost >= 4# And t - mFiltAt < 2000# Then hold = (InputAgo() < 300#)
            If Not hold Then
                mFiltAt = t
                mFiltSpent = 0
                PushWatches 3
                mFiltCost = mFiltSpent
            End If
        End If
    End If
End Sub

' ---- the still pictures

Private Function PicOn() As Boolean
    PicOn = (InStr(1, mOptions, "pic=keep", vbBinaryCompare) = 0)
End Function

Private Sub PicMark(ByVal n As Long)
    mPicDirty(n) = True
    mPicAt(n) = NowMs()
End Sub

Private Function PicPath(ByVal n As Long) As String
    PicPath = CacheRoot() & "\xlpic_" & LCase$(mDocId) & "_" & n & ".png"
End Function

' Called with every beat of the timer: a page whose cells changed a moment ago and that has been still since
' is drawn into a file (one page at a time; the drawing arrives a little later: PicArrived). This does not
' touch the workbook. Only a page that is shown large enough for a good picture is drawn.
Private Sub PicLook()
    Dim n As Long, t As Double, minW As Long
    On Error Resume Next
    If Not PicOn() Then Exit Sub
    t = NowMs()
    If mPicBusy > 0 Then
        If t - mPicBusyAt < 8000# Then Exit Sub
        ' the drawing never arrived
        mPicBusy = 0
        WvSnapEnd ""
    End If
    For n = 1 To mCount
        If mPicDirty(n) Then
            If t - mPicAt(n) > 700# Then
                minW = 480
                If mCw(n) > 0 Then minW = CLng(mCw(n) * 0.6)
                If mShown(n) And mState(n) = 2 And mFw(n) >= minW Then
                    If WvSnapBegin(n) Then
                        mPicDirty(n) = False
                        mPicBusy = n
                        mPicBusyAt = t
                        Exit Sub
                    End If
                    mPicAt(n) = t
                End If
            End If
        End If
    Next n
End Sub

Private Sub PicArrived(ByVal n As Long, ByVal ok As Boolean)
    Dim f As String
    On Error Resume Next
    If mPicBusy = n Then mPicBusy = 0
    f = PicPath(n)
    If Not ok Then f = ""
    If WvSnapEnd(f) Then
        If Len(f) > 0 Then
            mPicFile(n) = f
            mPicNew(n) = True
        End If
    End If
End Sub

' The shape that carries the still picture of page n: a rectangle filled with the picture (by itself, or in
' the group with the hint label). Nothing when there is none that can take a new picture.
Private Function PicShape(ByVal n As Long) As Shape
    Dim ws As Worksheet, shp As Shape, it As Shape, found As Shape
    On Error Resume Next
    Set ws = SheetOfPage(n)
    If ws Is Nothing Then Exit Function
    Set shp = ws.Shapes("htmlArea" & n)
    If shp Is Nothing Then Exit Function
    ' 6 = a group, 1 = a drawn shape (not a picture object)
    If shp.Type = 6 Then
        For Each it In shp.GroupItems
            If LCase$(it.Name) = "htmlpic" & n Then Set found = it
        Next it
    Else
        Set found = shp
    End If
    If found Is Nothing Then Exit Function
    If found.Type <> 1 Then Exit Function
    ' 6 = filled with a picture
    If found.Fill.Type <> 6 Then Exit Function
    Set PicShape = found
End Function

' The pictures on the sheets become the newest drawings of their pages. Returns how many were changed.
Private Function PicApply() As Long
    Dim n As Long, shp As Shape, cnt As Long
    On Error Resume Next
    If Not mLoaded Or mCount < 1 Then Exit Function
    If Not PicOn() Then Exit Function
    For n = 1 To mCount
        If mPicNew(n) Then
            mPicNew(n) = False
            Set shp = PicShape(n)
            If Not shp Is Nothing Then
                If XhFileExists(mPicFile(n)) Then
                    Err.Clear
                    shp.Fill.UserPicture mPicFile(n)
                    If Err.Number = 0 Then
                        cnt = cnt + 1
                        mPicSets = mPicSets + 1
                    Else
                        LogIt "picture of page " & n & " stays: " & Err.Description
                    End If
                End If
            End If
        End If
    Next n
    PicApply = cnt
End Function

' True when the workbook saves itself all the time (AutoSave of a file in the cloud). Asked by name: an Excel
' that does not know the word must still be able to read this code.
Private Function AutoSaves() As Boolean
    Dim v As Variant
    On Error Resume Next
    v = False
    v = CallByName(ThisWorkbook, "AutoSaveOn", VbGet)
    AutoSaves = CBool(v)
End Function

' Draws every page that is shown now and puts the drawings on the sheets as the still pictures (what a PC
' without macros, a Mac before the click, a phone and a printout show). Saving and printing do this by
' themselves for the pages whose cells changed. Returns how many pictures were changed.
Public Function XlHtml_UpdatePictures() As Long
    Dim n As Long, f As String
    On Error Resume Next
    If Not mUp Then Exit Function
    For n = 1 To mCount
        If mShown(n) And mState(n) = 2 Then
            f = PicPath(n)
            If WvSnap(n, f) Then
                mPicFile(n) = f
                mPicNew(n) = True
                mPicDirty(n) = False
            End If
        End If
    Next n
    XlHtml_UpdatePictures = PicApply()
End Function


' A truth value as the same word on every PC (joined to a text as it is, VBA writes it in the language of
' Windows: "Wahr", "Vrai", and what reads the text looks for "True").
Private Function BoolText(ByVal b As Boolean) As String
    If b Then BoolText = "True" Else BoolText = "False"
End Function

' For tests: the state of the still picture of page n.
Public Function XlHtml_PicState(ByVal n As Long) As String
    On Error Resume Next
    If n < 1 Or n > mCount Then Exit Function
    XlHtml_PicState = "dirty=" & BoolText(mPicDirty(n)) & " new=" & BoolText(mPicNew(n)) & " busy=" & mPicBusy & " sets=" & mPicSets & " file=" & mPicFile(n)
End Function

' For tests: what this code takes as the time since the person last pressed a key or moved the mouse, in
' milliseconds (0: the person is busy right now; a large number: nobody is there). A negative number: the
' real thing again. Tells how many watches wait to be read.
Public Function XlHtml_TestInput(ByVal ms As Double) As String
    Dim k As Long, cnt As Long, big As Long
    On Error Resume Next
    mFakeOn = (ms >= 0)
    mFakeAgo = ms
    For k = 1 To mWN
        If mWDirty(k) Then cnt = cnt + 1
        If mWCells(k) > XH_BIG Then big = big + 1
    Next k
    XlHtml_TestInput = "waiting=" & cnt & " large=" & big & " held=" & BoolText(mHeldAt > 0)
End Function

' ---- for tests and troubleshooting (Application.Run "XlHtml_Status" ...)

Public Function XlHtml_Status() As String
    Dim s As String, i As Long
    On Error Resume Next
    LoadData
    s = "xl-html " & XH_VERSION & " pages=" & mCount & " up=" & BoolText(mUp) & " paused=" & BoolText(mPaused) & " engineOff=" & BoolText(mEngineBad) & " host=" & CStr(mHost) & " timer=" & mTickMs & "ms ticks=" & mTicks & " sheet=" & mAreaSheet & " areas=" & mAreaN & " watches=" & mWN & " filters=" & mFiltN & " selects=" & mSelN & " writes=" & mSets & " reads=" & mReads & " cells=" & mReadCells & " pictures=" & mPicSets
    If mEngineBad Then s = s & " why=" & WvWhy
    s = s & vbLf & "work in ms: " & XlHtml_Perf() & vbLf
    If mUp Then
        For i = 1 To mCount
            If mHas(i) Then
                s = s & "page " & i & ": state=" & mState(i) & " shown=" & BoolText(mShown(i)) & " full=" & mFx(i) & "," & mFy(i) & " " & mFw(i) & "x" & mFh(i) & " visible=" & mVx(i) & "," & mVy(i) & " " & mVw(i) & "x" & mVh(i) & " zoom=" & Format$(mZoomF(i), "0.000") & " canvas=" & mCw(i) & "x" & mCh(i) & " kind=" & mKind(i) & " err=[" & mErr(i) & "]" & vbLf
            End If
        Next i
    End If
    XlHtml_Status = s & "--- log" & vbLf & mLog
End Function

' "LIVE" when page n is shown on the sheet, otherwise the state in words.
Public Function XlHtml_State(ByVal n As Long) As String
    On Error Resume Next
    XlHtml_State = "none"
    If mEngineBad Then XlHtml_State = "no-engine"
    If Not mUp Then Exit Function
    If n < 1 Or n > mCount Then Exit Function
    If mState(n) < 0 Then
        XlHtml_State = "failed"
    ElseIf mShown(n) And mState(n) = 2 Then
        XlHtml_State = "LIVE"
    ElseIf mShown(n) Then
        XlHtml_State = "shown-loading"
    ElseIf mState(n) = 2 Then
        XlHtml_State = "loaded"
    ElseIf mState(n) = 1 Then
        XlHtml_State = "loading"
    End If
End Function

' Screen rectangle of the container of page n and of the sheet window: "x,y,w,h|x,y,w,h" ("" when there is none).
Public Function XlHtml_Rect(ByVal n As Long) As String
    Dim r As RECT_T, q As RECT_T
    On Error Resume Next
    If Not mUp Then Exit Function
    If n < 1 Or n > mCount Then Exit Function
    If mBox(n) = 0 Then Exit Function
    If IsWindowVisible(mBox(n)) = 0 Then Exit Function
    GetWindowRect mBox(n), r
    GetWindowRect mHost, q
    XlHtml_Rect = r.Left & "," & r.Top & "," & (r.Right - r.Left) & "," & (r.Bottom - r.Top) & "|" & q.Left & "," & q.Top & "," & (q.Right - q.Left) & "," & (q.Bottom - q.Top)
End Function

' Where the picture of page n is on screen (the same numbers XlHtml_Rect should show when nothing is cut off).
Public Function XlHtml_AreaRect(ByVal n As Long) As String
    Dim win As Window, ws As Object, shp As Shape, pn As Pane, k As Long
    On Error Resume Next
    Set win = OwnWindow()
    Set ws = win.ActiveSheet
    For Each shp In ws.Shapes
        If AreaPage(shp.Name) = n Then
            Set pn = win.Panes(PaneOf(win, shp))
            XlHtml_AreaRect = pn.PointsToScreenPixelsX(shp.Left) & "," & pn.PointsToScreenPixelsY(shp.Top) & "," & (pn.PointsToScreenPixelsX(shp.Left + shp.Width) - pn.PointsToScreenPixelsX(shp.Left)) & "," & (pn.PointsToScreenPixelsY(shp.Top + shp.Height) - pn.PointsToScreenPixelsY(shp.Top))
            Exit Function
        End If
    Next shp
End Function

' Runs JavaScript in page n; the value comes back as JSON text.
Public Function XlHtml_Eval(ByVal n As Long, ByVal code As String) As String
    On Error Resume Next
    If Not mUp Then Exit Function
    XlHtml_Eval = WvEval(n, code)
End Function

' The page as it is now, as a PNG file. "OK" or "FAIL".
Public Function XlHtml_Snap(ByVal n As Long, ByVal file As String) As String
    On Error Resume Next
    XlHtml_Snap = "FAIL"
    If Not mUp Then Exit Function
    If WvSnap(n, file) Then XlHtml_Snap = "OK"
End Function

#End If
