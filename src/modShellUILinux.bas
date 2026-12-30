Attribute VB_Name = "modShellUILinux"
Option Explicit

'The dialogs and the small icons of the main window on Linux; the same public procedures as modShellUI.bas (Windows). Linux
'has no dialogs that are always there, so the program has its own (frmBrowse), and draws its own two icons.

Private Const ICON_FILE As Long = 0
Private Const ICON_FOLDER As Long = 1

Private Function Browse(ByVal Mode As Long, Title As String, Start As String, Name As String) As Boolean
  Load frmBrowse
  frmBrowse.Setup Mode, Title, Start, Name
  frmBrowse.Show vbModal, frmMain
  Browse = frmBrowse.Answer
End Function

'Returns the folder, or "" when cancelled. A name that ends with a space gets a "/" after it: the target box drops spaces at
'the end, and that would be another folder.
Public Function BrowseFolder(ByVal hWndOwner As LongPtr, Title As String) As String
  If Browse(BROWSE_FOLDER, Title, "", "") Then BrowseFolder = frmBrowse.Chosen(1)
  If Right$(BrowseFolder, 1) = " " Then BrowseFolder = (BrowseFolder & PATH_SEP)
  Unload frmBrowse
End Function

'Several files. Returns the number chosen; Files(1 To n) are full paths.
Public Function BrowseFiles(ByVal hWndOwner As LongPtr, Title As String, Files() As String) As Long
  Dim n As Long, i As Long
  If Browse(BROWSE_FILES, Title, "", "") Then
    n = frmBrowse.ChosenCount
    ReDim Files(1 To n)
    For i = 1 To n
      Files(i) = frmBrowse.Chosen(i)
    Next
  End If
  Unload frmBrowse
  BrowseFiles = n
End Function

'A job's error log. Current: the file now, or "" (then the dialog suggests DefaultName). A file that is there may be chosen
'without a question: the log is added to its end. Returns the full path, or "" when cancelled.
Public Function BrowseSaveFile(ByVal hWndOwner As LongPtr, Title As String, Current As String, DefaultName As String) As String
  Dim ok As Boolean, s As String
  If Len(Current) > 0 Then ok = Browse(BROWSE_SAVE, Title, FolderAbove(Current), ItemName(Current)) Else ok = Browse(BROWSE_SAVE, Title, "", DefaultName)
  If ok Then
    s = frmBrowse.Chosen(1)
    If InStr(ItemName(s), ".") = 0 Then s = (s & ".log")
  End If
  Unload frmBrowse
  BrowseSaveFile = s
End Function

'Draws icon Icon (SmallIconIndex), 16 x 16, at (X, Y) in pixels on a form or user control with AutoRedraw.
Public Sub DrawSmallIcon(Canvas As Object, ByVal Icon As Long, ByVal X As Long, ByVal Y As Long)
  If Icon = ICON_FOLDER Then
    Box Canvas, (X + 1), (Y + 2), (X + 6), (Y + 4), COLOR_YELLOW_PRESSED
    Box Canvas, (X + 1), (Y + 4), (X + 14), (Y + 13), COLOR_YELLOW_PRESSED
    Box Canvas, (X + 2), (Y + 6), (X + 13), (Y + 12), COLOR_YELLOW
  Else
    Box Canvas, (X + 3), (Y + 1), (X + 12), (Y + 14), COLOR_TEXT_DISABLED
    Box Canvas, (X + 4), (Y + 2), (X + 11), (Y + 13), COLOR_TEXT
    Box Canvas, (X + 6), (Y + 5), (X + 9), (Y + 5), COLOR_TEXT_DISABLED
    Box Canvas, (X + 6), (Y + 7), (X + 9), (Y + 7), COLOR_TEXT_DISABLED
    Box Canvas, (X + 6), (Y + 9), (X + 9), (Y + 9), COLOR_TEXT_DISABLED
  End If
End Sub

'A filled box in pixels, inclusive.
Private Sub Box(Canvas As Object, ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long, ByVal Color As Long)
  Canvas.Line ((X1 * Screen.TwipsPerPixelX), (Y1 * Screen.TwipsPerPixelY))-((X2 * Screen.TwipsPerPixelX), (Y2 * Screen.TwipsPerPixelY)), Color, BF
End Sub

Public Function SmallIconIndex(Path As String, ByVal IsFolder As Boolean) As Long
  If IsFolder Then SmallIconIndex = ICON_FOLDER Else SmallIconIndex = ICON_FILE
End Function
