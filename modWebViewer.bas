Attribute VB_Name = "modWebViewer"
'==============================================================
' Web Viewer - PowerPoint add-in (.ppam)
'
' Shows live, interactive web pages on slides.
' Each page opens in a Microsoft Edge app window placed exactly
' over a placeholder shape, with Edge's frame and title bar
' clipped away. Works in slide show and, optionally, in the
' normal editing view ("Live in editor").
'==============================================================
Option Explicit

Public Const TAG_URL As String = "WEBVIEWER_URL"
Public Const TAG_ZOOM As String = "WEBVIEWER_ZOOM"   ' page zoom in %, empty = 100
Private Const APP_NAME As String = "Web Viewer"

'--- Windows API ---
Private Type RECT
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type

Private Type POINTAPI
    X As Long
    Y As Long
End Type

Private Declare PtrSafe Function EnumWindows Lib "user32" (ByVal lpEnumFunc As LongPtr, ByVal lParam As LongPtr) As Long
Private Declare PtrSafe Function GetClassNameW Lib "user32" (ByVal hwnd As LongPtr, ByVal lpClassName As LongPtr, ByVal nMaxCount As Long) As Long
Private Declare PtrSafe Function IsWindowVisible Lib "user32" (ByVal hwnd As LongPtr) As Long
Private Declare PtrSafe Function IsWindow Lib "user32" (ByVal hwnd As LongPtr) As Long
Private Declare PtrSafe Function GetWindowThreadProcessId Lib "user32" (ByVal hwnd As LongPtr, lpdwProcessId As Long) As Long
Private Declare PtrSafe Function OpenProcess Lib "kernel32" (ByVal dwDesiredAccess As Long, ByVal bInheritHandle As Long, ByVal dwProcessId As Long) As LongPtr
Private Declare PtrSafe Function QueryFullProcessImageNameW Lib "kernel32" (ByVal hProcess As LongPtr, ByVal dwFlags As Long, ByVal lpExeName As LongPtr, lpdwSize As Long) As Long
Private Declare PtrSafe Function CloseHandle Lib "kernel32" (ByVal hObject As LongPtr) As Long
Private Declare PtrSafe Function SetWindowPos Lib "user32" (ByVal hwnd As LongPtr, ByVal hWndInsertAfter As LongPtr, ByVal X As Long, ByVal Y As Long, ByVal cx As Long, ByVal cy As Long, ByVal wFlags As Long) As Long
Private Declare PtrSafe Function GetClientRect Lib "user32" (ByVal hwnd As LongPtr, lpRect As RECT) As Long
Private Declare PtrSafe Function ClientToScreen Lib "user32" (ByVal hwnd As LongPtr, lpPoint As POINTAPI) As Long
Private Declare PtrSafe Function PostMessageW Lib "user32" (ByVal hwnd As LongPtr, ByVal wMsg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As Long
Private Declare PtrSafe Function SendMessageW Lib "user32" (ByVal hwnd As LongPtr, ByVal wMsg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr
Private Declare PtrSafe Function SetForegroundWindow Lib "user32" (ByVal hwnd As LongPtr) As Long
Private Declare PtrSafe Function FindWindowW Lib "user32" (ByVal lpClassName As LongPtr, ByVal lpWindowName As LongPtr) As LongPtr
Private Declare PtrSafe Function FindWindowExW Lib "user32" (ByVal hWndParent As LongPtr, ByVal hWndChildAfter As LongPtr, ByVal lpszClass As LongPtr, ByVal lpszWindow As LongPtr) As LongPtr
Private Declare PtrSafe Function GetWindow Lib "user32" (ByVal hwnd As LongPtr, ByVal uCmd As Long) As LongPtr
Private Declare PtrSafe Function GetWindowRect Lib "user32" (ByVal hwnd As LongPtr, lpRect As RECT) As Long
Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
#If Win64 Then
Private Declare PtrSafe Function SetWindowLongPtrW Lib "user32" (ByVal hwnd As LongPtr, ByVal nIndex As Long, ByVal dwNewLong As LongPtr) As LongPtr
#Else
Private Declare PtrSafe Function SetWindowLongPtrW Lib "user32" Alias "SetWindowLongW" (ByVal hwnd As LongPtr, ByVal nIndex As Long, ByVal dwNewLong As LongPtr) As LongPtr
#End If
Private Declare PtrSafe Function SetTimer Lib "user32" (ByVal hwnd As LongPtr, ByVal nIDEvent As LongPtr, ByVal uElapse As Long, ByVal lpTimerFunc As LongPtr) As LongPtr
Private Declare PtrSafe Function KillTimer Lib "user32" (ByVal hwnd As LongPtr, ByVal uIDEvent As LongPtr) As Long
Private Declare PtrSafe Function ShowWindow Lib "user32" (ByVal hwnd As LongPtr, ByVal nCmdShow As Long) As Long
Private Declare PtrSafe Function IsIconic Lib "user32" (ByVal hwnd As LongPtr) As Long
Private Declare PtrSafe Function GetDpiForSystem Lib "user32" () As Long
Private Declare PtrSafe Function DwmSetWindowAttribute Lib "dwmapi" (ByVal hwnd As LongPtr, ByVal dwAttribute As Long, ByRef pvAttribute As Long, ByVal cbAttribute As Long) As Long
Private Declare PtrSafe Function CreateRectRgn Lib "gdi32" (ByVal x1 As Long, ByVal y1 As Long, ByVal x2 As Long, ByVal y2 As Long) As LongPtr
Private Declare PtrSafe Function DeleteObject Lib "gdi32" (ByVal hObject As LongPtr) As Long
Private Declare PtrSafe Function SetWindowRgn Lib "user32" (ByVal hwnd As LongPtr, ByVal hRgn As LongPtr, ByVal bRedraw As Long) As Long
Private Declare PtrSafe Function GetWindowRgnBox Lib "user32" (ByVal hwnd As LongPtr, lprc As RECT) As Long

Private Const DWMWA_NCRENDERING_POLICY As Long = 2
Private Const DWMNCRP_DISABLED As Long = 1
Private Const DWMWA_WINDOW_CORNER_PREFERENCE As Long = 33
Private Const DWMWCP_DONOTROUND As Long = 1
Private Const DWMWA_BORDER_COLOR As Long = 34
Private Const DWMWA_COLOR_NONE As Long = &HFFFFFFFE
Private Const WM_NCHITTEST As Long = &H84
Private Const HTCLIENT As Long = 1
Private Const HTCAPTION As Long = 2
Private Const GW_OWNER As Long = 4
Private Const GWLP_HWNDPARENT As Long = -8
Private Const SWP_NOACTIVATE As Long = &H10
Private Const SWP_SHOWWINDOW As Long = &H40
Private Const SW_HIDE As Long = 0
Private Const HWND_TOPMOST As Long = -1
Private Const WM_CLOSE As Long = &H10
Private Const PROCESS_QUERY_LIMITED_INFORMATION As Long = &H1000

Public gEvents As clsAppEvents
Private mOpen As Collection        ' Edge windows opened for the slide show
Private mEnum As Collection        ' EnumWindows result
Private mShownSlideId As Long      ' slide currently being served
Private mBarH As Collection        ' Edge title bar height per window

' --- "Live in editor" mode ---
Private mEditOn As Boolean
Private mTimer As LongPtr
Private mBusy As Boolean
Private mEditWins As Collection    ' items: Array(Edge hwnd, shape name)
Private mEditKey As String         ' presentation|slide currently shown
' Points -> screen pixels mapping (pixels = A * points + B), cached
' because PowerPoint only provides it while the slide pane is active
Private mMapOk As Boolean
Private mAx As Double, mBx As Double, mAy As Double, mBy As Double
Private mMapKey As String

'==============================================================
' Add-in load / unload
'==============================================================
Public Sub Auto_Open()
    Set gEvents = New clsAppEvents
    Set gEvents.App = Application
    ' The buttons live on the "Web Viewer" ribbon tab (customUI in the .ppam):
    ' remove the toolbar created by early versions, if any.
    On Error Resume Next
    Application.CommandBars(APP_NAME).Delete
End Sub

Public Sub Auto_Close()
    On Error Resume Next
    StopEditView
    CloseWebWindows
    Set gEvents = Nothing
End Sub

'==============================================================
' "Web Viewer" ribbon tab callbacks
'==============================================================
Public Sub WVR_Insert(control As IRibbonControl)
    WV_InsertWebPage
End Sub

Public Sub WVR_EditUrl(control As IRibbonControl)
    WV_EditUrl
End Sub

Public Sub WVR_Zoom(control As IRibbonControl)
    WV_SetZoom
End Sub

Public Sub WVR_ToggleEdit(control As IRibbonControl, pressed As Boolean)
    If pressed <> mEditOn Then WV_ToggleEditView
End Sub

Public Sub WVR_GetEditPressed(control As IRibbonControl, ByRef returnedVal)
    returnedVal = mEditOn
End Sub

Public Sub WVR_ToggleBar(control As IRibbonControl, pressed As Boolean)
    SaveSetting "WebViewer", "Options", "ShowEdgeBar", IIf(pressed, "1", "0")
End Sub

Public Sub WVR_GetBarPressed(control As IRibbonControl, ByRef returnedVal)
    returnedVal = WV_ShowEdgeBar()
End Sub

Public Sub WVR_OpenBrowser(control As IRibbonControl)
    WV_PreviewSelected
End Sub

Public Sub WVR_About(control As IRibbonControl)
    WV_About
End Sub

' Edge title bar (dark, with - [] X): shown, or clipped away.
' Per-user setting; default: hidden.
Public Function WV_ShowEdgeBar() As Boolean
    WV_ShowEdgeBar = (GetSetting("WebViewer", "Options", "ShowEdgeBar", "0") = "1")
End Function

'==============================================================
' Commands
'==============================================================
Public Sub WV_InsertWebPage()
    Dim sld As Slide, shp As Shape
    Dim url As String, w As Single, h As Single

    Set sld = CurrentSlide()
    If sld Is Nothing Then
        MsgBox "Select a slide first (Normal view).", vbExclamation, APP_NAME
        Exit Sub
    End If

    url = NormalizeUrl(InputBox("Address of the website to show:", "Insert web page", "https://"))
    If Len(url) = 0 Then Exit Sub

    w = ActivePresentation.PageSetup.SlideWidth
    h = ActivePresentation.PageSetup.SlideHeight
    Set shp = sld.Shapes.AddShape(msoShapeRectangle, w * 0.05, h * 0.05, w * 0.9, h * 0.9)
    shp.Name = "WebViewer_" & Format(Now, "hhnnss")
    With shp.Fill
        .Visible = msoTrue
        .Solid
        .ForeColor.RGB = RGB(242, 242, 242)
    End With
    ' thin neutral outline: it is the frame around the page
    ' (change or remove it with "Border" on the Web Viewer tab)
    shp.Line.Visible = msoTrue
    shp.Line.ForeColor.RGB = RGB(191, 191, 191)
    shp.Line.Weight = 1
    shp.Line.DashStyle = msoLineSolid
    ApplyUrl shp, url
    shp.Select
    RefreshEditView
End Sub

Public Sub WV_EditUrl()
    Dim shp As Shape, url As String
    Set shp = SelectedWebShape()
    If shp Is Nothing Then Exit Sub
    url = NormalizeUrl(InputBox("New address:", "Edit URL", shp.Tags(TAG_URL)))
    If Len(url) = 0 Then Exit Sub
    ApplyUrl shp, url
    RefreshEditView
End Sub

' Page zoom for the selected frame (useful for pages that switch
' to their "phone" layout when the space is small)
Public Sub WV_SetZoom()
    Dim shp As Shape, s As String, z As Long
    Set shp = SelectedWebShape()
    If shp Is Nothing Then Exit Sub
    s = InputBox("Page zoom for this frame (in %, 25-300)." & vbCrLf & vbCrLf & _
                 "Below 100% the page shows more content in the same space, " & _
                 "like Ctrl and - in the browser.", "Page zoom", CStr(ShapeZoom(shp)))
    If Len(Trim$(s)) = 0 Then Exit Sub
    z = CLng(Val(Replace(s, "%", "")))
    If z < 25 Or z > 300 Then
        MsgBox "Enter a value between 25 and 300.", vbExclamation, APP_NAME
        Exit Sub
    End If
    If z = 100 Then shp.Tags.Delete TAG_ZOOM Else shp.Tags.Add TAG_ZOOM, CStr(z)
    RefreshEditView
End Sub

Public Sub WV_PreviewSelected()
    Dim shp As Shape
    Set shp = SelectedWebShape()
    If shp Is Nothing Then Exit Sub
    CreateObject("WScript.Shell").Run "msedge.exe """ & shp.Tags(TAG_URL) & """", 1, False
End Sub

Public Sub WV_About()
    MsgBox "Web Viewer for PowerPoint" & vbCrLf & vbCrLf & _
        "1. 'Insert web page' adds a placeholder frame." & vbCrLf & _
        "2. Move and resize the frame where you want the website." & vbCrLf & _
        "3. In the slide show (F5) the website opens in Microsoft Edge" & vbCrLf & _
        "   exactly over the frame and closes when the slide changes." & vbCrLf & _
        "4. 'Live in editor' shows the websites in Normal view too." & vbCrLf & _
        "   Turn it off before moving or resizing a frame." & vbCrLf & vbCrLf & _
        "To use the keyboard again after clicking inside a website," & vbCrLf & _
        "click a point of the slide outside the web frame.", _
        vbInformation, APP_NAME
End Sub

Private Sub ApplyUrl(shp As Shape, url As String)
    shp.Tags.Add TAG_URL, url
    shp.AlternativeText = "Web page: " & url
    With shp.TextFrame.TextRange
        .Text = "Web page" & vbCr & url & vbCr & "(visible in the slide show or with 'Live in editor')"
        .Font.Color.RGB = RGB(90, 90, 90)
        .Font.Size = 16
        .ParagraphFormat.Alignment = ppAlignCenter
    End With
    SetClickAction shp
End Sub

' In the slide show, clicking the frame (e.g. after closing the page
' with its X) reopens the page in place. The click is a hyperlink to
' the same slide: PowerPoint re-enters it and the slide-change event
' reopens any closed pages.
Private Sub SetClickAction(shp As Shape)
    Dim sld As Slide
    On Error Resume Next
    Set sld = shp.Parent
    With shp.ActionSettings(ppMouseClick)
        .Action = ppActionHyperlink
        .Hyperlink.Address = ""
        .Hyperlink.SubAddress = sld.SlideID & "," & sld.SlideIndex & ","
    End With
End Sub

Private Function IsSameSlideLink(shp As Shape) As Boolean
    Dim sld As Slide
    On Error Resume Next
    Set sld = shp.Parent
    With shp.ActionSettings(ppMouseClick)
        IsSameSlideLink = (.Action = ppActionHyperlink) And _
            (Left$(.Hyperlink.SubAddress, Len(CStr(sld.SlideID)) + 1) = sld.SlideID & ",")
    End With
End Function

' True if at least one web page we opened is still there
Private Function AnyWebWindowOpen() As Boolean
    Dim v As Variant
    If mOpen Is Nothing Then Exit Function
    For Each v In mOpen
        If IsWindow(CLngPtr(v)) Then AnyWebWindowOpen = True: Exit Function
    Next v
End Function

'==============================================================
' Slide show: called from clsAppEvents
'==============================================================
Public Sub WV_OnSlide(ByVal Wn As SlideShowWindow)
    Dim sld As Slide, shp As Shape
    On Error Resume Next
    Set sld = Wn.View.Slide
    If sld Is Nothing Then Exit Sub
    ' Same slide with its pages still open: nothing to do
    ' (if the user closed them with the X, reopen them)
    If sld.SlideID = mShownSlideId And AnyWebWindowOpen() Then Exit Sub

    CloseWebWindows
    mShownSlideId = sld.SlideID

    For Each shp In sld.Shapes
        If Len(shp.Tags(TAG_URL)) > 0 Then
            ' frames created by older versions: update their click action
            If Not IsSameSlideLink(shp) Then SetClickAction shp
            ShowWebWindow Wn, shp
        End If
    Next shp
End Sub

Public Sub WV_OnEnd()
    CloseWebWindows
    mShownSlideId = 0
End Sub

Public Sub CloseWebWindows()
    Dim v As Variant
    On Error Resume Next
    If mOpen Is Nothing Then Exit Sub
    For Each v In mOpen
        If IsWindow(CLngPtr(v)) Then PostMessageW CLngPtr(v), WM_CLOSE, 0, 0
    Next v
    Set mOpen = New Collection
End Sub

Private Sub ShowWebWindow(ByVal Wn As SlideShowWindow, shp As Shape)
    Dim hShow As LongPtr, rc As RECT, pt As POINTAPI
    Dim sw As Double, sh As Double, scl As Double, offX As Double, offY As Double
    Dim x As Long, y As Long, w As Long, h As Long
    Dim hEdge As LongPtr, i As Long

    hShow = SlideShowHwnd(Wn)
    If hShow = 0 Then Exit Sub

    ' Frame rectangle on screen, in pixels (slide is letterboxed in the window)
    GetClientRect hShow, rc
    pt.X = 0: pt.Y = 0
    ClientToScreen hShow, pt
    sw = PresentationOf(Wn).PageSetup.SlideWidth
    sh = PresentationOf(Wn).PageSetup.SlideHeight
    scl = (rc.Right - rc.Left) / sw
    If (rc.Bottom - rc.Top) / sh < scl Then scl = (rc.Bottom - rc.Top) / sh
    offX = ((rc.Right - rc.Left) - sw * scl) / 2
    offY = ((rc.Bottom - rc.Top) - sh * scl) / 2
    x = pt.X + CLng(offX + shp.Left * scl)
    y = pt.Y + CLng(offY + shp.Top * scl)
    w = CLng(shp.Width * scl)
    h = CLng(shp.Height * scl)
    ' keep the frame's outline (the page "border") visible
    i = BorderPx(shp, scl)
    x = x + i: y = y + i: w = w - 2 * i: h = h - 2 * i

    hEdge = LaunchEdge(shp.Tags(TAG_URL), ShapeZoom(shp))
    If hEdge = 0 Then Exit Sub

    If mOpen Is Nothing Then Set mOpen = New Collection
    mOpen.Add hEdge

    ' Put the window over the frame, always on top
    ' (Edge may move while loading: keep re-placing it for ~2 s)
    For i = 1 To 8
        PlaceWebWindow hEdge, HWND_TOPMOST, x, y, x + w, y + h, SWP_SHOWWINDOW, True
        Sleep 250
        DoEvents
    Next i

    ' Give the keyboard back to the slide show (arrows / clicker)
    SetForegroundWindow hShow
End Sub

' Removes the shadow, rounded corners and accent border that
' Windows 11 adds to windows, so the page looks part of the slide
Private Sub NoWindowShadow(ByVal hwnd As LongPtr)
    Dim v As Long
    On Error Resume Next
    v = DWMNCRP_DISABLED: DwmSetWindowAttribute hwnd, DWMWA_NCRENDERING_POLICY, v, 4
    v = DWMWCP_DONOTROUND: DwmSetWindowAttribute hwnd, DWMWA_WINDOW_CORNER_PREFERENCE, v, 4
    v = DWMWA_COLOR_NONE: DwmSetWindowAttribute hwnd, DWMWA_BORDER_COLOR, v, 4
End Sub

' Positions the Edge window so that its page area covers exactly the
' rectangle (x1,y1)-(x2,y2), and clips away Edge's resize frame and
' (unless enabled) its title bar with a window region.
' Edge may drop the region when it resizes: it is re-applied.
Private Sub PlaceWebWindow(ByVal hEdge As LongPtr, ByVal hAfter As LongPtr, _
        ByVal x1 As Long, ByVal y1 As Long, ByVal x2 As Long, ByVal y2 As Long, _
        ByVal flags As Long, Optional ByVal force As Boolean = False)
    Dim wr As RECT, cr As RECT, rb As RECT, pr As RECT, pt As POINTAPI
    Dim hRgn As LongPtr, hPage As LongPtr
    Dim l As Long, t As Long, r As Long, b As Long, bh As Long, moved As Boolean
    On Error Resume Next
    GetWindowRect hEdge, wr
    GetClientRect hEdge, cr
    pt.X = 0: pt.Y = 0
    ClientToScreen hEdge, pt
    l = pt.X - wr.Left: t = pt.Y - wr.Top
    r = wr.Right - (pt.X + cr.Right): b = wr.Bottom - (pt.Y + cr.Bottom)
    If l < 0 Or l > 40 Then l = 0
    If t < 0 Or t > 40 Then t = 0
    If r < 0 Or r > 40 Then r = 0
    If b < 0 Or b > 40 Then b = 0
    ' Title bar hidden: the visible part starts where the page starts
    ' (Edge's page child window); the bar stays above it, clipped
    If Not WV_ShowEdgeBar() Then
        hPage = FindWindowExW(hEdge, 0, StrPtr("Chrome_RenderWidgetHostHWND"), 0)
        If hPage <> 0 Then
            GetWindowRect hPage, pr
            ' +1: the last row above the page is still the bar's dark line
            If pr.Top - wr.Top > t And pr.Top - wr.Top < 120 Then t = pr.Top - wr.Top + 1
        Else
            ' page child window not created (yet): ask Edge where the bar ends
            bh = TitleBarHeight(hEdge, wr)
            If bh > t Then t = bh
        End If
    End If

    If force Or IsWindowVisible(hEdge) = 0 Or wr.Left <> x1 - l Or wr.Top <> y1 - t _
       Or wr.Right <> x2 + r Or wr.Bottom <> y2 + b Then
        SetWindowPos hEdge, hAfter, x1 - l, y1 - t, (x2 - x1) + l + r, (y2 - y1) + t + b, flags
        NoWindowShadow hEdge
        moved = True
    End If

    ' region = page area only (window-relative coordinates)
    rb.Left = -1
    If GetWindowRgnBox(hEdge, rb) = 0 Or moved Or rb.Left <> l Or rb.Top <> t _
       Or rb.Right <> l + (x2 - x1) Or rb.Bottom <> t + (y2 - y1) Then
        hRgn = CreateRectRgn(l, t, l + (x2 - x1), t + (y2 - y1))
        If SetWindowRgn(hEdge, hRgn, 1) = 0 Then DeleteObject hRgn
    End If
End Sub

' Height (pixels from the window top) of Edge's title bar, found by
' asking Edge what is under each row (WM_NCHITTEST): the first row
' that answers "client area" after the caption is where the page starts.
' Cached per window; 0 if it cannot be determined.
Private Function TitleBarHeight(ByVal hEdge As LongPtr, wr As RECT) As Long
    Dim x As Long, y As Long, res As LongPtr, seenBar As Boolean, k As String
    On Error Resume Next
    If mBarH Is Nothing Then Set mBarH = New Collection
    k = "h" & CStr(hEdge)
    TitleBarHeight = mBarH(k)
    If Err.Number = 0 Then Exit Function
    Err.Clear
    TitleBarHeight = 0
    x = (wr.Left + wr.Right) \ 2
    If x < 0 Or wr.Top < 0 Then Exit Function
    For y = wr.Top To wr.Top + 120
        res = SendMessageW(hEdge, WM_NCHITTEST, 0, CLngPtr(y) * &H10000 + CLngPtr(x))
        If res = HTCAPTION Then
            seenBar = True
        ElseIf res = HTCLIENT And seenBar Then
            TitleBarHeight = y - wr.Top
            mBarH.Add TitleBarHeight, k
            Exit Function
        End If
    Next y
End Function

' Width in pixels of the inner half of the frame's outline: the page
' stops there so the outline stays visible as a border.
' 0 if the frame has no outline ("No Outline").
Private Function BorderPx(shp As Shape, ByVal pxPerPt As Double) As Long
    On Error Resume Next
    If shp.Line.Visible = msoTrue Then
        BorderPx = Int(shp.Line.Weight * pxPerPt / 2 + 0.5)
        If BorderPx < 1 Then BorderPx = 1
    End If
End Function

' Zoom (in %) of a frame: 100 if not set or invalid
Public Function ShapeZoom(shp As Shape) As Long
    Dim z As Long
    On Error Resume Next
    z = CLng(Val(shp.Tags(TAG_ZOOM)))
    If z < 25 Or z > 300 Then z = 100
    ShapeZoom = z
End Function

' Opens the URL in an Edge "app" window and returns its handle (0 on failure)
Private Function LaunchEdge(ByVal url As String, Optional ByVal zoom As Long = 100) As LongPtr
    Dim before As Collection, i As Long, hEdge As LongPtr
    Dim dataDir As String, extra As String, dpi As Long
    ' Dedicated Edge profile: the user's normal Edge windows are never touched.
    ' Edge has no per-window zoom at launch, so each zoom level uses its own
    ' profile with a fixed device scale factor.
    ' --disable-direct-composition is required: with DirectComposition Edge
    ' ignores the window region and its frame shows up as a black border.
    dataDir = Environ$("LOCALAPPDATA") & "\WebViewerEdge"
    If zoom <> 100 Then
        On Error Resume Next
        dpi = GetDpiForSystem()
        On Error GoTo 0
        If dpi <= 0 Then dpi = 96
        dataDir = dataDir & "_z" & zoom
        extra = " --force-device-scale-factor=" & Replace(Format(dpi / 96# * zoom / 100#, "0.00"), ",", ".")
    End If
    Set before = EdgeWindows()
    CreateObject("WScript.Shell").Run "msedge.exe --user-data-dir=""" & dataDir & """" & extra & _
        " --no-first-run --no-default-browser-check --disable-features=Translate,msEdgeTranslate" & _
        " --disable-direct-composition" & _
        " --new-window --app=""" & url & """", 1, False
    For i = 1 To 100                ' wait up to ~10 seconds (first launch)
        Sleep 100
        DoEvents
        hEdge = NewWindow(before, EdgeWindows())
        If hEdge <> 0 Then Exit For
    Next i
    If hEdge <> 0 Then NoWindowShadow hEdge
    LaunchEdge = hEdge
End Function

'==============================================================
' "Live in editor" mode: live pages in Normal view too
'==============================================================
Public Sub WV_ToggleEditView()
    If mEditOn Then
        StopEditView
    Else
        mEditOn = True
        mEditKey = ""
        Set mEditWins = New Collection
        mTimer = SetTimer(0, 0, 300, AddressOf WV_TimerProc)
    End If
End Sub

Private Sub StopEditView()
    On Error Resume Next
    If mTimer <> 0 Then KillTimer 0, mTimer
    mTimer = 0
    mEditOn = False
    CloseEditWindows
    mEditKey = ""
End Sub

Private Sub CloseEditWindows()
    Dim v As Variant
    On Error Resume Next
    If mEditWins Is Nothing Then Exit Sub
    For Each v In mEditWins
        If IsWindow(CLngPtr(v(0))) Then PostMessageW CLngPtr(v(0)), WM_CLOSE, 0, 0
    Next v
    Set mEditWins = New Collection
End Sub

' Forces a reload (e.g. after changing a URL or inserting a frame)
Private Sub RefreshEditView()
    If mEditOn Then mEditKey = ""
End Sub

' Called by the timer every 300 ms. Must never raise errors.
Public Sub WV_TimerProc(ByVal hwnd As LongPtr, ByVal uMsg As Long, ByVal idEvent As LongPtr, ByVal dwTime As Long)
    On Error Resume Next
    If mBusy Or Not mEditOn Then Exit Sub
    mBusy = True
    EditTick
    mBusy = False
End Sub

Private Sub EditTick()
    Dim win As DocumentWindow, sld As Slide, shp As Shape, key As String
    Dim v As Variant, hEdge As LongPtr, hPpt As LongPtr, okView As Boolean
    Dim x1 As Long, y1 As Long, x2 As Long, y2 As Long, bw As Long
    On Error Resume Next

    ' During a slide show the slide-show code is in charge
    If SlideShowWindows.Count > 0 Then
        If mEditWins.Count > 0 Then CloseEditWindows
        mEditKey = ""
        Exit Sub
    End If

    Set win = Nothing
    Set win = Application.ActiveWindow
    If win Is Nothing Then HideEditWindows: Exit Sub
    okView = (win.ViewType = ppViewNormal Or win.ViewType = ppViewSlide)
    If okView Then Set sld = win.View.Slide
    If sld Is Nothing Or Not okView Then HideEditWindows: Exit Sub

    hPpt = FindWindowW(StrPtr("PPTFrameClass"), 0)   ' foreground PowerPoint window
    If IsIconic(hPpt) Then HideEditWindows: Exit Sub

    ' Slide or presentation changed: close and reopen
    key = win.Presentation.FullName & "|" & sld.SlideID
    If key <> mEditKey Then
        CloseEditWindows
        mEditKey = key
        For Each shp In sld.Shapes
            If Len(shp.Tags(TAG_URL)) > 0 Then
                hEdge = LaunchEdge(shp.Tags(TAG_URL), ShapeZoom(shp))
                If hEdge <> 0 Then
                    ShowWindow hEdge, SW_HIDE     ' stays hidden until it is in place
                    ' owned by PowerPoint: stays above it, but goes
                    ' behind when switching to another program
                    SetWindowLongPtrW hEdge, GWLP_HWNDPARENT, hPpt
                    mEditWins.Add Array(hEdge, shp.Name)
                End If
            End If
            If Not mEditOn Then Exit Sub
        Next shp
    End If

    ' Without a valid coordinate mapping it is better to hide
    ' than to put the page in the wrong place
    If Not UpdateMap(win) Then HideEditWindows: Exit Sub

    ' Align each window with its frame (zoom, scrolling, moves)
    For Each v In mEditWins
        hEdge = CLngPtr(v(0))
        If IsWindow(hEdge) Then
            Set shp = Nothing
            Set shp = sld.Shapes(CStr(v(1)))
            If shp Is Nothing Then
                PostMessageW hEdge, WM_CLOSE, 0, 0      ' frame deleted
            Else
                bw = BorderPx(shp, mAx)
                x1 = CLng(mAx * shp.Left + mBx) + bw
                y1 = CLng(mAy * shp.Top + mBy) + bw
                x2 = CLng(mAx * (shp.Left + shp.Width) + mBx) - bw
                y2 = CLng(mAy * (shp.Top + shp.Height) + mBy) - bw
                If x2 - x1 < 20 Or y2 - y1 < 20 Then
                    ShowWindow hEdge, SW_HIDE             ' too small / invalid
                Else
                    PlaceWebWindow hEdge, 0, x1, y1, x2, y2, SWP_NOACTIVATE Or SWP_SHOWWINDOW
                End If
            End If
        End If
    Next v
End Sub

' Updates the points->pixels mapping. PowerPoint only provides it while
' the slide pane is active (not the thumbnails): otherwise the last valid
' one is reused, as long as the window has not changed.
Private Function UpdateMap(win As DocumentWindow) As Boolean
    Dim x0 As Long, x1 As Long, y0 As Long, y1 As Long
    On Error GoTo noMap
    x0 = win.PointsToScreenPixelsX(0)
    x1 = win.PointsToScreenPixelsX(1000)
    y0 = win.PointsToScreenPixelsY(0)
    y1 = win.PointsToScreenPixelsY(1000)
    If x1 <= x0 Or y1 <= y0 Then GoTo noMap
    mAx = (x1 - x0) / 1000#: mBx = x0
    mAy = (y1 - y0) / 1000#: mBy = y0
    mMapKey = MapKey(win)
    mMapOk = True
    UpdateMap = True
    Exit Function
noMap:
    UpdateMap = mMapOk And (MapKey(win) = mMapKey)
End Function

Private Function MapKey(win As DocumentWindow) As String
    On Error Resume Next
    ' (no View.Zoom: with the thumbnails pane active it returns their zoom)
    MapKey = win.Caption & "|" & win.Left & "|" & win.Top & "|" & _
             win.Width & "|" & win.Height & "|" & win.WindowState & "|" & win.SplitHorizontal
End Function

Private Sub HideEditWindows()
    Dim v As Variant
    On Error Resume Next
    If mEditWins Is Nothing Then Exit Sub
    For Each v In mEditWins
        If IsWindowVisible(CLngPtr(v(0))) Then ShowWindow CLngPtr(v(0)), SW_HIDE
    Next v
End Sub

Private Function SlideShowHwnd(ByVal Wn As SlideShowWindow) As LongPtr
    ' Slide show window (the audience one)
    SlideShowHwnd = FindWindowW(StrPtr("screenClass"), 0)
End Function

Private Function PresentationOf(ByVal Wn As SlideShowWindow) As Presentation
    On Error Resume Next
    Set PresentationOf = Wn.Presentation
    If PresentationOf Is Nothing Then Set PresentationOf = ActivePresentation
End Function

'==============================================================
' Finding Edge windows
'==============================================================
Public Function WV_EnumProc(ByVal hwnd As LongPtr, ByVal lParam As LongPtr) As Long
    Dim buf As String, n As Long
    If IsWindowVisible(hwnd) <> 0 Then
        buf = String$(64, vbNullChar)
        n = GetClassNameW(hwnd, StrPtr(buf), 64)
        If Left$(buf, n) = "Chrome_WidgetWin_1" Then
            If IsEdgeProcess(hwnd) Then mEnum.Add hwnd, CStr(hwnd)
        End If
    End If
    WV_EnumProc = 1
End Function

Private Function EdgeWindows() As Collection
    Set mEnum = New Collection
    EnumWindows AddressOf WV_EnumProc, 0
    Set EdgeWindows = mEnum
End Function

' New main Edge window: not present before, without an owner
' (excludes popups/bubbles), and the largest one.
Private Function NewWindow(before As Collection, after As Collection) As LongPtr
    Dim v As Variant, found As Boolean, r As RECT, area As Double, best As Double
    For Each v In after
        found = False
        On Error Resume Next
        found = Not IsEmpty(before(CStr(v)))
        On Error GoTo 0
        If Not found And GetWindow(CLngPtr(v), GW_OWNER) = 0 Then
            GetWindowRect CLngPtr(v), r
            area = CDbl(r.Right - r.Left) * CDbl(r.Bottom - r.Top)
            If area > 200# * 150# And area > best Then
                best = area
                NewWindow = CLngPtr(v)
            End If
        End If
    Next v
End Function

Private Function IsEdgeProcess(ByVal hwnd As LongPtr) As Boolean
    Dim pid As Long, hProc As LongPtr, buf As String, n As Long
    GetWindowThreadProcessId hwnd, pid
    hProc = OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, 0, pid)
    If hProc = 0 Then Exit Function
    buf = String$(520, vbNullChar)
    n = 520
    If QueryFullProcessImageNameW(hProc, 0, StrPtr(buf), n) <> 0 Then
        IsEdgeProcess = (LCase$(Right$(Left$(buf, n), 10)) = "msedge.exe")
    End If
    CloseHandle hProc
End Function

'==============================================================
' Utilities
'==============================================================
Private Function CurrentSlide() As Slide
    On Error Resume Next
    Set CurrentSlide = ActiveWindow.View.Slide
    If CurrentSlide Is Nothing Then Set CurrentSlide = ActiveWindow.Selection.SlideRange(1)
End Function

Private Function SelectedWebShape() As Shape
    Dim shp As Shape
    On Error Resume Next
    Set shp = ActiveWindow.Selection.ShapeRange(1)
    On Error GoTo 0
    If shp Is Nothing Then
        MsgBox "Select a frame created with 'Insert web page'.", vbExclamation, APP_NAME
    ElseIf Len(shp.Tags(TAG_URL)) = 0 Then
        MsgBox "The selected shape is not a Web Viewer frame.", vbExclamation, APP_NAME
        Set shp = Nothing
    End If
    Set SelectedWebShape = shp
End Function

Private Function NormalizeUrl(ByVal url As String) As String
    url = Trim$(url)
    If url = "" Or LCase$(url) = "https://" Or LCase$(url) = "http://" Then
        NormalizeUrl = ""
    ElseIf InStr(1, url, "://") = 0 Then
        NormalizeUrl = "https://" & url
    Else
        NormalizeUrl = url
    End If
    NormalizeUrl = Replace(NormalizeUrl, """", "%22")
End Function
