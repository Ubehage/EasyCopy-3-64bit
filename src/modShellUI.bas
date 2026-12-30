Attribute VB_Name = "modShellUI"
Option Explicit

'Windows' own dialogs and icons for the main window, all Unicode: "Add folder..." and the target's "..."
'(SHBrowseForFolderW), "Add files..." (GetOpenFileNameW, several files), and the shell's small icons for the
'source list (SHGetFileInfoW). Icons are looked up by name and attributes only (SHGFI_USEFILEATTRIBUTES), so
'the source disk is never read for them.

Private Const BIF_RETURNONLYFSDIRS As Long = &H1
Private Const BIF_NEWDIALOGSTYLE As Long = &H40
Private Const MAX_PATH_W As Long = 32768

Private Const OFN_ALLOWMULTISELECT As Long = &H200
Private Const OFN_EXPLORER As Long = &H80000
Private Const OFN_FILEMUSTEXIST As Long = &H1000
Private Const OFN_HIDEREADONLY As Long = &H4
Private Const OFN_NOCHANGEDIR As Long = &H8
Private Const OFN_PATHMUSTEXIST As Long = &H800

Private Const SHGFI_SYSICONINDEX As Long = &H4000
Private Const SHGFI_SMALLICON As Long = &H1
Private Const SHGFI_USEFILEATTRIBUTES As Long = &H10
Private Const FILE_ATTRIBUTE_DIRECTORY As Long = &H10
Private Const FILE_ATTRIBUTE_NORMAL As Long = &H80

Private Type BROWSEINFOW
  hwndOwner As LongPtr
  pidlRoot As LongPtr
  pszDisplayName As LongPtr
  lpszTitle As LongPtr
  ulFlags As Long
  lpfn As LongPtr
  lParam As LongPtr
  iImage As Long
End Type

Private Type OPENFILENAMEW
  lStructSize As Long
  hwndOwner As LongPtr
  hInstance As LongPtr
  lpstrFilter As LongPtr
  lpstrCustomFilter As LongPtr
  nMaxCustFilter As Long
  nFilterIndex As Long
  lpstrFile As LongPtr
  nMaxFile As Long
  lpstrFileTitle As LongPtr
  nMaxFileTitle As Long
  lpstrInitialDir As LongPtr
  lpstrTitle As LongPtr
  Flags As Long
  nFileOffset As Integer
  nFileExtension As Integer
  lpstrDefExt As LongPtr
  lCustData As LongPtr
  lpfnHook As LongPtr
  lpTemplateName As LongPtr
  pvReserved As LongPtr
  dwReserved As Long
  FlagsEx As Long
End Type

Private Type SHFILEINFOW
  hIcon As LongPtr
  iIcon As Long
  dwAttributes As Long
  szDisplayName(0 To 519) As Byte
  szTypeName(0 To 159) As Byte
End Type

Private Declare Function SU_SHBrowseForFolderW Lib "shell32" Alias "SHBrowseForFolderW" (lpbi As BROWSEINFOW) As LongPtr
Private Declare Function SU_SHGetPathFromIDListW Lib "shell32" Alias "SHGetPathFromIDListW" (ByVal pidl As LongPtr, ByVal pszPath As LongPtr) As Long
Private Declare Sub SU_CoTaskMemFree Lib "ole32" Alias "CoTaskMemFree" (ByVal pv As LongPtr)
Private Declare Function SU_GetOpenFileNameW Lib "comdlg32" Alias "GetOpenFileNameW" (ofn As OPENFILENAMEW) As Long
Private Declare Function SU_GetSaveFileNameW Lib "comdlg32" Alias "GetSaveFileNameW" (ofn As OPENFILENAMEW) As Long
Private Declare Function SU_SHGetFileInfoW Lib "shell32" Alias "SHGetFileInfoW" (ByVal pszPath As LongPtr, ByVal dwFileAttributes As Long, psfi As SHFILEINFOW, ByVal cbFileInfo As Long, ByVal uFlags As Long) As LongPtr
Private Declare Function SU_ImageList_Draw Lib "comctl32" Alias "ImageList_Draw" (ByVal himl As LongPtr, ByVal i As Long, ByVal hdcDst As LongPtr, ByVal X As Long, ByVal Y As Long, ByVal fStyle As Long) As Long

Private Const ILD_TRANSPARENT As Long = 1

Dim m_IconList As LongPtr

'Windows' folder dialog. Returns the folder, or "" when cancelled.
Public Function BrowseFolder(ByVal hWndOwner As LongPtr, Title As String) As String
  Dim bi As BROWSEINFOW, pidl As LongPtr, s As String, p As Long
  s = String$(MAX_PATH_W, vbNullChar)
  bi.hwndOwner = hWndOwner
  bi.lpszTitle = StrPtr(Title)
  bi.ulFlags = (BIF_RETURNONLYFSDIRS Or BIF_NEWDIALOGSTYLE)
  pidl = SU_SHBrowseForFolderW(bi)
  If pidl = 0 Then Exit Function
  If SU_SHGetPathFromIDListW(pidl, StrPtr(s)) <> 0 Then
    p = InStr(s, vbNullChar)
    If p > 0 Then BrowseFolder = Left$(s, (p - 1))
  End If
  Call SU_CoTaskMemFree(pidl)
End Function

'Windows' file dialog, several files. Returns the number chosen; Files(1 To n) are full paths.
Public Function BrowseFiles(ByVal hWndOwner As LongPtr, Title As String, Files() As String) As Long
  Dim ofn As OPENFILENAMEW, buf As String, filterText As String, parts() As String, n As Long, i As Long, startDir As String
  buf = String$(MAX_PATH_W, vbNullChar)
  filterText = ("All files" & vbNullChar & "*.*" & vbNullChar & vbNullChar)
  With ofn
    .lStructSize = LenB(ofn)
    .hwndOwner = hWndOwner
    .lpstrFilter = StrPtr(filterText)
    .nFilterIndex = 1
    .lpstrFile = StrPtr(buf)
    .nMaxFile = MAX_PATH_W
    .lpstrTitle = StrPtr(Title)
    .Flags = (OFN_ALLOWMULTISELECT Or OFN_EXPLORER Or OFN_FILEMUSTEXIST Or OFN_HIDEREADONLY Or OFN_NOCHANGEDIR)
  End With
  If SU_GetOpenFileNameW(ofn) = 0 Then Exit Function
  'One file: its full path. Several: the folder, then each name; all ended by a zero, two at the end.
  i = InStr(buf, (vbNullChar & vbNullChar))
  If i = 0 Then Exit Function
  parts = Split(Left$(buf, (i - 1)), vbNullChar)
  If UBound(parts) = 0 Then
    ReDim Files(1 To 1)
    Files(1) = parts(0)
    BrowseFiles = 1
    Exit Function
  End If
  startDir = parts(0)
  If Right$(startDir, 1) <> "\" Then startDir = (startDir & "\")
  n = UBound(parts)
  ReDim Files(1 To n)
  For i = 1 To n
    Files(i) = (startDir & parts(i))
  Next
  BrowseFiles = n
End Function

'Windows' "Save as" dialog, for a job's error log (owner, 2026-12-07). Current: the file now, or "" (then
'the dialog suggests DefaultName). An existing file may be chosen without a question: the log is added to
'its end. Returns the full path, or "" when cancelled.
Public Function BrowseSaveFile(ByVal hWndOwner As LongPtr, Title As String, Current As String, DefaultName As String) As String
  Dim ofn As OPENFILENAMEW, buf As String, filterText As String, ext As String, i As Long
  If Len(Current) > 0 Then buf = Current Else buf = DefaultName
  buf = (buf & String$((MAX_PATH_W - Len(buf)), vbNullChar))
  filterText = ("Log files (*.log)" & vbNullChar & "*.log" & vbNullChar & "Text files (*.txt)" & vbNullChar & "*.txt" & vbNullChar & "All files" & vbNullChar & "*.*" & vbNullChar & vbNullChar)
  ext = "log"
  With ofn
    .lStructSize = LenB(ofn)
    .hwndOwner = hWndOwner
    .lpstrFilter = StrPtr(filterText)
    .nFilterIndex = 1
    .lpstrFile = StrPtr(buf)
    .nMaxFile = MAX_PATH_W
    .lpstrTitle = StrPtr(Title)
    .lpstrDefExt = StrPtr(ext)
    .Flags = (OFN_EXPLORER Or OFN_PATHMUSTEXIST Or OFN_HIDEREADONLY Or OFN_NOCHANGEDIR)
  End With
  If SU_GetSaveFileNameW(ofn) = 0 Then Exit Function
  i = InStr(buf, vbNullChar)
  If i > 0 Then BrowseSaveFile = Left$(buf, (i - 1)) Else BrowseSaveFile = buf
End Function

'Draws icon Icon (SmallIconIndex) at (X, Y) in pixels on a form or user control with AutoRedraw. The image list is
'the shell's own, shared by the system: never destroy it.
Public Sub DrawSmallIcon(Canvas As Object, ByVal Icon As Long, ByVal X As Long, ByVal Y As Long)
  Dim fi As SHFILEINFOW
  If m_IconList = 0 Then m_IconList = SU_SHGetFileInfoW(StrPtr("x"), FILE_ATTRIBUTE_NORMAL, fi, LenB(fi), (SHGFI_SYSICONINDEX Or SHGFI_SMALLICON Or SHGFI_USEFILEATTRIBUTES))
  If m_IconList <> 0 Then Call SU_ImageList_Draw(m_IconList, Icon, Canvas.hDC, X, Y, ILD_TRANSPARENT)
End Sub

'A source's icon in that list: a folder's, or the one for the file's type (by its name only).
Public Function SmallIconIndex(Path As String, ByVal IsFolder As Boolean) As Long
  Dim fi As SHFILEINFOW, a As Long
  If IsFolder Then a = FILE_ATTRIBUTE_DIRECTORY Else a = FILE_ATTRIBUTE_NORMAL
  If SU_SHGetFileInfoW(StrPtr(Path), a, fi, LenB(fi), (SHGFI_SYSICONINDEX Or SHGFI_SMALLICON Or SHGFI_USEFILEATTRIBUTES)) <> 0 Then
    SmallIconIndex = fi.iIcon
  Else
    SmallIconIndex = -1
  End If
End Function
