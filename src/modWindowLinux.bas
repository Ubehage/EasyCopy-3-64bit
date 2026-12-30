Attribute VB_Name = "modWindowLinux"
Option Explicit

'What the program's windows need beyond VB's own forms, on Linux; the same public procedures as modWindow.bas (Windows).
'A form's hWnd is its X window. This module talks to the X server over a connection of its own, and asks the window manager
'as a taskbar or another tool would.

Private Const PROP_CARDINAL As Long = 6
Private Const PROP_WINDOW As Long = 33
Private Const CLIENT_MESSAGE As Long = 33
Private Const TO_MANAGER As Long = &H180000     'SubstructureNotify, SubstructureRedirect
Private Const HINT_MINSIZE As Long = 16         'PMinSize
Private Const STATE_REMOVE As Long = 0
Private Const STATE_ADD As Long = 1

Private Type XL_HINTS              'XSizeHints
  Flags As LongLong
  X As Long
  Y As Long
  Width As Long
  Height As Long
  MinWidth As Long
  MinHeight As Long
  Rest(0 To 10) As Long
End Type

Private Declare Function XOpenDisplay Lib "libX11.so.6" (ByVal Name As LongPtr) As LongPtr
Private Declare Function XDefaultScreen Lib "libX11.so.6" (ByVal Dpy As LongPtr) As Long
Private Declare Function XDefaultRootWindow Lib "libX11.so.6" (ByVal Dpy As LongPtr) As LongPtr
Private Declare Function XInternAtom Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Name As String, ByVal OnlyIfExists As Long) As LongPtr
Private Declare Function XGetWindowProperty Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Window As LongPtr, ByVal Prop As LongPtr, ByVal Offset As LongPtr, ByVal Length As LongPtr, ByVal Delete As Long, ByVal Kind As LongPtr, GotKind As LongPtr, GotFormat As Long, Count As LongPtr, After As LongPtr, Data As LongPtr) As Long
Private Declare Function XFree Lib "libX11.so.6" (ByVal Data As LongPtr) As Long
Private Declare Function XSendEvent Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Window As LongPtr, ByVal Propagate As Long, ByVal Mask As LongPtr, ByVal Ev As LongPtr) As Long
Private Declare Function XSync Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Discard As Long) As Long
Private Declare Function XMapWindow Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Window As LongPtr) As Long
Private Declare Function XWithdrawWindow Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Window As LongPtr, ByVal Screen As Long) As Long
Private Declare Function XGetWMNormalHints Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Window As LongPtr, Hints As XL_HINTS, Supplied As LongPtr) As Long
Private Declare Sub XSetWMNormalHints Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Window As LongPtr, Hints As XL_HINTS)

Dim m_Dpy As LongPtr
Dim m_Root As LongPtr
Dim m_MinWnd As LongPtr       'the window with a smallest size, 0 = none
Dim m_MinWidth As Long        'pixels, the whole window
Dim m_MinHeight As Long

Private Function HasDisplay() As Boolean
  If m_Dpy = 0 Then
    m_Dpy = XOpenDisplay(0)
    If m_Dpy <> 0 Then m_Root = XDefaultRootWindow(m_Dpy)
  End If
  HasDisplay = (m_Dpy <> 0)
End Function

'A window's property as numbers (V, 0 to the result - 1); 0 when it has none.
Private Function Numbers(ByVal Window As LongPtr, Name As String, ByVal Kind As Long, V() As LongLong) As Long
  Dim k As LongPtr, f As Long, n As LongPtr, more As LongPtr, p As LongPtr
  If XGetWindowProperty(m_Dpy, Window, XInternAtom(m_Dpy, Name, 0), 0, 4096, 0, Kind, k, f, n, more, p) <> 0 Then Exit Function
  If (f = 32) And (n > 0) Then
    ReDim V(0 To (CLng(n) - 1))
    CopyMemory V(0), ByVal p, (n * 8)
    Numbers = CLng(n)
  End If
  If p <> 0 Then Call XFree(p)
End Function

Private Function TitleOf(ByVal Window As LongPtr) As String
  Dim k As LongPtr, f As Long, n As LongPtr, more As LongPtr, p As LongPtr
  If XGetWindowProperty(m_Dpy, Window, XInternAtom(m_Dpy, "_NET_WM_NAME", 0), 0, 1024, 0, 0, k, f, n, more, p) <> 0 Then Exit Function
  If (f = 8) And (n > 0) Then TitleOf = TextAt(p)
  If p <> 0 Then Call XFree(p)
End Function

'Asks the window manager for something about Window.
Private Sub Ask(ByVal Window As LongPtr, What As String, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong, ByVal D As LongLong)
  Dim e(0 To 23) As LongLong
  e(0) = CLIENT_MESSAGE
  e(4) = Window
  e(5) = XInternAtom(m_Dpy, What, 0)
  e(6) = 32
  e(7) = A
  e(8) = B
  e(9) = C
  e(10) = D
  Call XSendEvent(m_Dpy, m_Root, 0, TO_MANAGER, VarPtr(e(0)))
  Call XSync(m_Dpy, 0)
End Sub

'The window can't be made smaller than this (pixels, the whole window). For one window: the main window.
Public Sub SetMinWindowSize(ByVal hWnd As LongPtr, ByVal Width As Long, ByVal Height As Long)
  m_MinWnd = hWnd
  m_MinWidth = Width
  m_MinHeight = Height
  KeepMinWindowSize
End Sub

'Call when that window has another size: UBE tells the window manager its size again then, without the smallest one.
Public Sub KeepMinWindowSize()
  Dim h As XL_HINTS, s As LongPtr, v() As LongLong, w As Long, t As Long
  If m_MinWnd = 0 Then Exit Sub
  If HasDisplay() = False Then Exit Sub
  If XGetWMNormalHints(m_Dpy, m_MinWnd, h, s) = 0 Then Exit Sub
  w = m_MinWidth
  t = m_MinHeight
  If Numbers(m_MinWnd, "_NET_FRAME_EXTENTS", PROP_CARDINAL, v) = 4 Then
    w = (w - CLng(v(0)) - CLng(v(1)))
    t = (t - CLng(v(2)) - CLng(v(3)))
  End If
  If ((h.Flags And HINT_MINSIZE) <> 0) And (h.MinWidth = w) And (h.MinHeight = t) Then Exit Sub
  h.Flags = (h.Flags Or HINT_MINSIZE)
  h.MinWidth = w
  h.MinHeight = t
  XSetWMNormalHints m_Dpy, m_MinWnd, h
  Call XSync(m_Dpy, 0)
End Sub

'Call before the window closes.
Public Sub EndMinWindowSize()
  m_MinWnd = 0
End Sub

'The program's icon: UBE gives its windows the icon of the project.
Public Sub SetWindowIcon(ByVal hWnd As LongPtr)
End Sub

Public Sub WindowOnTop(ByVal hWnd As LongPtr, ByVal OnTop As Boolean)
  If HasDisplay() = False Then Exit Sub
  Ask hWnd, "_NET_WM_STATE", IIf(OnTop, STATE_ADD, STATE_REMOVE), XInternAtom(m_Dpy, "_NET_WM_STATE_ABOVE", 0), 0, 1
End Sub

'(2: asked for by the user, through another window than this one.)
Public Sub WindowToFront(ByVal hWnd As LongPtr)
  If HasDisplay() Then Ask hWnd, "_NET_ACTIVE_WINDOW", 2, 0, 0, 0
End Sub

'Shows or hides a window past VB (frmWorker: while a modal dialog is open).
Public Sub WindowVisible(ByVal hWnd As LongPtr, ByVal Visible As Boolean)
  If HasDisplay() = False Then Exit Sub
  If Visible Then Call XMapWindow(m_Dpy, hWnd) Else Call XWithdrawWindow(m_Dpy, hWnd, XDefaultScreen(m_Dpy))
  Call XSync(m_Dpy, 0)
End Sub

'Windows wants the active program's consent before another one may come to the front; X does not.
Public Sub AllowToFront(ByVal ProcessID As Long)
End Sub

'Brings process ProcessID's window with this title to the front, restored if it is minimized.
Public Sub ProcessWindowToFront(ByVal ProcessID As Long, Title As String)
  Dim v() As LongLong, p() As LongLong, i As Long
  If HasDisplay() = False Then Exit Sub
  For i = 0 To (Numbers(m_Root, "_NET_CLIENT_LIST", PROP_WINDOW, v) - 1)
    If Numbers(v(i), "_NET_WM_PID", PROP_CARDINAL, p) > 0 Then
      If (p(0) = ProcessID) And (TitleOf(v(i)) = Title) Then
        Ask v(i), "_NET_ACTIVE_WINDOW", 2, 0, 0, 0
        Exit For
      End If
    End If
  Next
End Sub

'Opens a file with the program the user has for it. (The shell starts it and ends at once, so nobody has to wait.)
Public Sub OpenDocument(ByVal hWnd As LongPtr, Path As String)
  Dim a(0 To 4) As String, code As Long
  a(0) = "/bin/sh"
  a(1) = "-c"
  a(2) = "(xdg-open ""$1"" || gio open ""$1"") &"
  a(3) = "sh"
  a(4) = Path
  Call RunProgram(a, code)
End Sub
