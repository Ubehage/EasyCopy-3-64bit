Attribute VB_Name = "modWindow"
Option Explicit

'What the program's windows need from Windows beyond VB's own forms. The Linux version has a module with the same
'public procedures (modWindowLinux.bas); the forms call only these.

Private Type WN_POINT
  X As Long
  Y As Long
End Type

Private Type MINMAXINFO
  ptReserved As WN_POINT
  ptMaxSize As WN_POINT
  ptMaxPosition As WN_POINT
  ptMinTrackSize As WN_POINT
  ptMaxTrackSize As WN_POINT
End Type

Private Const GWLP_WNDPROC As Long = -4
Private Const WM_GETMINMAXINFO As Long = &H24
Private Const WM_SETICON As Long = &H80
Private Const ICON_SMALL As Long = 0
Private Const ICON_BIG As Long = 1
Private Const IMAGE_ICON As Long = 1
Private Const SW_HIDE As Long = 0
Private Const SW_SHOWNORMAL As Long = 1
Private Const SW_SHOW As Long = 5
Private Const SW_RESTORE As Long = 9
Private Const HWND_TOPMOST As Long = -1
Private Const HWND_NOTOPMOST As Long = -2
Private Const SWP_NOSIZE As Long = &H1
Private Const SWP_NOMOVE As Long = &H2
Private Const FORM_CLASS As String = "UBE.Form"     'the window class of UBE's forms

Private Declare Function SetWindowLongPtr Lib "user32" Alias "SetWindowLongPtrA" (ByVal hWnd As LongPtr, ByVal nIndex As Long, ByVal dwNewLong As LongPtr) As LongPtr
Private Declare Function CallWindowProc Lib "user32" Alias "CallWindowProcA" (ByVal lpPrevWndFunc As LongPtr, ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr
Private Declare Function LoadImageW Lib "user32" (ByVal hInst As LongPtr, ByVal lpszName As LongPtr, ByVal uType As Long, ByVal cxDesired As Long, ByVal cyDesired As Long, ByVal fuLoad As Long) As LongPtr
Private Declare Function SendMessageW Lib "user32" (ByVal hWnd As LongPtr, ByVal wMsg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr
Private Declare Function SetWindowPos Lib "user32" (ByVal hWnd As LongPtr, ByVal hWndInsertAfter As LongPtr, ByVal X As Long, ByVal Y As Long, ByVal cX As Long, ByVal cY As Long, ByVal wFlags As Long) As Long
Private Declare Function ShowWindow Lib "user32" (ByVal hWnd As LongPtr, ByVal nCmdShow As Long) As Long
Private Declare Function SetForegroundWindow Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare Function AllowSetForegroundWindow Lib "user32" (ByVal dwProcessId As Long) As Long
Private Declare Function FindWindowExW Lib "user32" (ByVal hWndParent As LongPtr, ByVal hWndChildAfter As LongPtr, ByVal lpszClass As LongPtr, ByVal lpszWindow As LongPtr) As LongPtr
Private Declare Function GetWindowThreadProcessId Lib "user32" (ByVal hWnd As LongPtr, lpdwProcessId As Long) As Long
Private Declare Function IsIconic Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare Function ShellExecuteW Lib "shell32" (ByVal hWnd As LongPtr, ByVal lpOperation As LongPtr, ByVal lpFile As LongPtr, ByVal lpParameters As LongPtr, ByVal lpDirectory As LongPtr, ByVal nShowCmd As Long) As LongPtr

Private m_OldProc As LongPtr
Private m_HookedWnd As LongPtr
Private m_MinWidth As Long    'the smallest window size, pixels
Private m_MinHeight As Long

'The window can't be made smaller than this (pixels, the whole window). For one window: the main window.
Public Sub SetMinWindowSize(ByVal hWnd As LongPtr, ByVal Width As Long, ByVal Height As Long)
  m_MinWidth = Width
  m_MinHeight = Height
  If m_HookedWnd <> 0 Then Exit Sub
  m_OldProc = SetWindowLongPtr(hWnd, GWLP_WNDPROC, AddressOf MinSizeProc)
  If m_OldProc <> 0 Then m_HookedWnd = hWnd
End Sub

'Call when that window has another size: nothing to do on Windows.
Public Sub KeepMinWindowSize()
End Sub

'Call before the window closes.
Public Sub EndMinWindowSize()
  If m_HookedWnd = 0 Then Exit Sub
  Call SetWindowLongPtr(m_HookedWnd, GWLP_WNDPROC, m_OldProc)
  m_HookedWnd = 0
End Sub

Public Function MinSizeProc(ByVal hWnd As LongPtr, ByVal uMsg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr
  Dim mmi As MINMAXINFO
  MinSizeProc = CallWindowProc(m_OldProc, hWnd, uMsg, wParam, lParam)
  If (uMsg = WM_GETMINMAXINFO) And (m_MinWidth > 0) Then
    Call CopyMemory(mmi, ByVal lParam, LenB(mmi))
    mmi.ptMinTrackSize.X = m_MinWidth
    mmi.ptMinTrackSize.Y = m_MinHeight
    Call CopyMemory(ByVal lParam, mmi, LenB(mmi))
  End If
End Function

'The program's icon (the EXE's first icon) in the title bar and the taskbar.
Public Sub SetWindowIcon(ByVal hWnd As LongPtr)
  Dim h As LongPtr
  h = LoadImageW(App.hInstance, 1, IMAGE_ICON, 16, 16, 0)
  If h <> 0 Then Call SendMessageW(hWnd, WM_SETICON, ICON_SMALL, h)
  h = LoadImageW(App.hInstance, 1, IMAGE_ICON, 32, 32, 0)
  If h <> 0 Then Call SendMessageW(hWnd, WM_SETICON, ICON_BIG, h)
End Sub

Public Sub WindowOnTop(ByVal hWnd As LongPtr, ByVal OnTop As Boolean)
  Call SetWindowPos(hWnd, IIf(OnTop, HWND_TOPMOST, HWND_NOTOPMOST), 0, 0, 0, 0, (SWP_NOSIZE Or SWP_NOMOVE))
End Sub

Public Sub WindowToFront(ByVal hWnd As LongPtr)
  Call SetForegroundWindow(hWnd)
End Sub

'Shows or hides a window past VB (frmWorker: while a modal dialog is open).
Public Sub WindowVisible(ByVal hWnd As LongPtr, ByVal Visible As Boolean)
  Call ShowWindow(hWnd, IIf(Visible, SW_SHOW, SW_HIDE))
End Sub

'Lets process ProcessID bring its window to the front: Windows allows that only with the active program's consent.
Public Sub AllowToFront(ByVal ProcessID As Long)
  Call AllowSetForegroundWindow(ProcessID)
End Sub

'Brings process ProcessID's window with this title to the front, restored if it is minimized.
Public Sub ProcessWindowToFront(ByVal ProcessID As Long, Title As String)
  Dim h As LongPtr, p As Long
  Do
    h = FindWindowExW(0, h, StrPtr(FORM_CLASS), StrPtr(Title))
    If h = 0 Then Exit Do
    Call GetWindowThreadProcessId(h, p)
    If p = ProcessID Then
      If IsIconic(h) <> 0 Then Call ShowWindow(h, SW_RESTORE)
      Call SetForegroundWindow(h)
      Exit Do
    End If
  Loop
End Sub

'Opens a file with the program the user has for it.
Public Sub OpenDocument(ByVal hWnd As LongPtr, Path As String)
  Call ShellExecuteW(hWnd, StrPtr("open"), StrPtr(Path), 0, 0, SW_SHOWNORMAL)
End Sub
