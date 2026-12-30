Attribute VB_Name = "modFileWindows"
Option Explicit

'Files and folders on Windows (modFile.bas has the rules). modFileLinux.bas has the same public procedures.

Public Const PATH_SEP As String = "\"
Public Const ERR_NOT_FOUND As Long = 2
Public Const ERR_NO_MEMORY As Long = 8
Public Const ERR_PAST_END As Long = 38           'the file is shorter than it was
Public Const ERR_DISK_FULL As Long = 112
Public Const ERR_NOT_SAME_DEVICE As Long = 17
Public Const ERR_DIR_NOT_EMPTY As Long = 145
Public Const LINKS_ARE_FILES As Boolean = False
Public Const DELETE_NEEDS_WRITABLE As Boolean = True    'a read-only file or folder can't be deleted

Private Const ERROR_INVALID_FUNCTION As Long = 1
Private Const ERROR_ACCESS_DENIED As Long = 5
Private Const ERROR_NO_MORE_FILES As Long = 18
Private Const ERROR_NOT_SUPPORTED As Long = 50
Private Const ERROR_INVALID_PARAMETER As Long = 87
Private Const ERROR_ALREADY_EXISTS As Long = 183
Private Const ERROR_REQUEST_ABORTED As Long = 1235
Private Const GENERIC_READ As Long = &H80000000
Private Const GENERIC_WRITE As Long = &H40000000
Private Const DELETE_ACCESS As Long = &H10000
Private Const FILE_WRITE_ATTRIBUTES As Long = &H100
Private Const FILE_SHARE_ALL As Long = &H7
Private Const FILE_SHARE_READWRITE As Long = &H3   'the target: SetFileEnd may open a second handle to it
Private Const CREATE_ALWAYS As Long = 2
Private Const OPEN_EXISTING As Long = 3
Private Const OPEN_ALWAYS As Long = 4
Private Const FILE_FLAG_BACKUP_SEMANTICS As Long = &H2000000
Private Const FILE_FLAG_NO_BUFFERING As Long = &H20000000
Private Const FILE_FLAG_SEQUENTIAL_SCAN As Long = &H8000000
Private Const FILE_BEGIN As Long = 0
Private Const FILE_END As Long = 2
Private Const MOVEFILE_REPLACE_EXISTING As Long = &H1
Private Const MOVEFILE_WRITE_THROUGH As Long = &H8
Private Const FIND_EX_INFO_BASIC As Long = 1
Private Const FIND_FIRST_EX_LARGE_FETCH As Long = 2
Private Const FORMAT_MESSAGE_FROM_SYSTEM As Long = &H1000
Private Const FORMAT_MESSAGE_IGNORE_INSERTS As Long = &H200
Private Const COPY_FILE_NO_BUFFERING As Long = &H1000
Private Const FILE_ID_INFO As Long = 18
Private Const VOLUME_NAME_DOS As Long = 0
Private Const VOLUME_NAME_GUID As Long = 1
Private Const MEM_COMMIT As Long = &H1000
Private Const MEM_RESERVE As Long = &H2000
Private Const MEM_RELEASE As Long = &H8000&
Private Const PAGE_READWRITE As Long = &H4
Private Const PROGRESS_CANCEL As Long = 1
Private Const CSIDL_APPDATA As Long = &H1A
Private Const ALIGN_SIZE As Long = 4096            'unbuffered I/O: sectors up to this size

Private Type FW_LONGS
  Low As Long
  High As Long
End Type

Private Type FW_CUR
  Value As Currency
End Type

Private Type FW_TIME               'a FILETIME, 4-byte aligned as in Windows' structures
  Low As Long
  High As Long
End Type

Private Type FW_TIME64
  Value As LongLong
End Type

Private Type FW_FILEDATA           'WIN32_FILE_ATTRIBUTE_DATA
  Attributes As Long
  Created As FW_TIME
  Accessed As FW_TIME
  Written As FW_TIME
  SizeHigh As Long
  SizeLow As Long
End Type

Private Type FW_HANDLEDATA         'BY_HANDLE_FILE_INFORMATION
  Attributes As Long
  Created As FW_TIME
  Accessed As FW_TIME
  Written As FW_TIME
  VolumeSerial As Long
  SizeHigh As Long
  SizeLow As Long
  Links As Long
  IndexHigh As Long
  IndexLow As Long
End Type

Private Type FW_FILEID             'FILE_ID_INFO
  VolumeSerial As LongLong
  Id1 As LongLong
  Id2 As LongLong
End Type

Private Type FW_FINDDATA           'WIN32_FIND_DATAW
  Attributes As Long
  Created As FW_TIME
  Accessed As FW_TIME
  Written As FW_TIME
  SizeHigh As Long
  SizeLow As Long
  Reserved0 As Long
  Reserved1 As Long
  FileName(0 To 519) As Byte
  AltName(0 To 27) As Byte
End Type

Private Declare Function CreateFileW Lib "kernel32" (ByVal lpFileName As LongPtr, ByVal dwDesiredAccess As Long, ByVal dwShareMode As Long, ByVal lpSecurityAttributes As LongPtr, ByVal dwCreationDisposition As Long, ByVal dwFlagsAndAttributes As Long, ByVal hTemplateFile As LongPtr) As LongPtr
Private Declare Function ReadFile Lib "kernel32" (ByVal hFile As LongPtr, ByVal lpBuffer As LongPtr, ByVal nNumberOfBytesToRead As Long, lpNumberOfBytesRead As Long, ByVal lpOverlapped As LongPtr) As Long
Private Declare Function WriteFile Lib "kernel32" (ByVal hFile As LongPtr, ByVal lpBuffer As LongPtr, ByVal nNumberOfBytesToWrite As Long, lpNumberOfBytesWritten As Long, ByVal lpOverlapped As LongPtr) As Long
Private Declare Function SetFilePointerEx Lib "kernel32" (ByVal hFile As LongPtr, ByVal liDistanceToMove As Currency, lpNewFilePointer As Currency, ByVal dwMoveMethod As Long) As Long
Private Declare Function SetEndOfFile Lib "kernel32" (ByVal hFile As LongPtr) As Long
Private Declare Function FlushFileBuffers Lib "kernel32" (ByVal hFile As LongPtr) As Long
Private Declare Function GetFileSizeEx Lib "kernel32" (ByVal hFile As LongPtr, lpFileSize As Currency) As Long
Private Declare Function SetFileTime Lib "kernel32" (ByVal hFile As LongPtr, ByVal lpCreationTime As LongPtr, ByVal lpLastAccessTime As LongPtr, ByVal lpLastWriteTime As LongPtr) As Long
Private Declare Function FW_CloseHandle Lib "kernel32" Alias "CloseHandle" (ByVal hObject As LongPtr) As Long
Private Declare Function GetFileAttributesW Lib "kernel32" (ByVal lpFileName As LongPtr) As Long
Private Declare Function GetFileAttributesExW Lib "kernel32" (ByVal lpFileName As LongPtr, ByVal fInfoLevelId As Long, lpFileInformation As FW_FILEDATA) As Long
Private Declare Function GetFileInformationByHandle Lib "kernel32" (ByVal hFile As LongPtr, lpFileInformation As FW_HANDLEDATA) As Long
Private Declare Function GetFileInformationByHandleEx Lib "kernel32" (ByVal hFile As LongPtr, ByVal FileInformationClass As Long, lpFileInformation As FW_FILEID, ByVal dwBufferSize As Long) As Long
Private Declare Function GetFinalPathNameByHandleW Lib "kernel32" (ByVal hFile As LongPtr, ByVal lpszFilePath As LongPtr, ByVal cchFilePath As Long, ByVal dwFlags As Long) As Long
Private Declare Function SetFileAttributesW Lib "kernel32" (ByVal lpFileName As LongPtr, ByVal dwFileAttributes As Long) As Long
Private Declare Function DeleteFileW Lib "kernel32" (ByVal lpFileName As LongPtr) As Long
Private Declare Function CreateDirectoryW Lib "kernel32" (ByVal lpPathName As LongPtr, ByVal lpSecurityAttributes As LongPtr) As Long
Private Declare Function RemoveDirectoryW Lib "kernel32" (ByVal lpPathName As LongPtr) As Long
Private Declare Function MoveFileExW Lib "kernel32" (ByVal lpExistingFileName As LongPtr, ByVal lpNewFileName As LongPtr, ByVal dwFlags As Long) As Long
Private Declare Function CopyFileExW Lib "kernel32" (ByVal lpExistingFileName As LongPtr, ByVal lpNewFileName As LongPtr, ByVal lpProgressRoutine As LongPtr, ByVal lpData As LongPtr, ByVal pbCancel As LongPtr, ByVal dwCopyFlags As Long) As Long
Private Declare Function FindFirstFileExW Lib "kernel32" (ByVal lpFileName As LongPtr, ByVal fInfoLevelId As Long, lpFindFileData As FW_FINDDATA, ByVal fSearchOp As Long, ByVal lpSearchFilter As LongPtr, ByVal dwAdditionalFlags As Long) As LongPtr
Private Declare Function FindNextFileW Lib "kernel32" (ByVal hFindFile As LongPtr, lpFindFileData As FW_FINDDATA) As Long
Private Declare Function FindClose Lib "kernel32" (ByVal hFindFile As LongPtr) As Long
Private Declare Function GetDiskFreeSpaceW Lib "kernel32" (ByVal lpRootPathName As LongPtr, lpSectorsPerCluster As Long, lpBytesPerSector As Long, lpNumberOfFreeClusters As Long, lpTotalNumberOfClusters As Long) As Long
Private Declare Function GetDiskFreeSpaceExW Lib "kernel32" (ByVal lpDirectoryName As LongPtr, lpFreeBytesAvailable As Currency, lpTotalNumberOfBytes As Currency, lpTotalNumberOfFreeBytes As Currency) As Long
Private Declare Function GetFullPathNameW Lib "kernel32" (ByVal lpFileName As LongPtr, ByVal nBufferLength As Long, ByVal lpBuffer As LongPtr, ByVal lpFilePart As LongPtr) As Long
Private Declare Function FormatMessageW Lib "kernel32" (ByVal dwFlags As Long, ByVal lpSource As LongPtr, ByVal dwMessageId As Long, ByVal dwLanguageId As Long, ByVal lpBuffer As LongPtr, ByVal nSize As Long, ByVal Arguments As LongPtr) As Long
Private Declare Function VirtualAlloc Lib "kernel32" (ByVal lpAddress As LongPtr, ByVal dwSize As LongPtr, ByVal flAllocationType As Long, ByVal flProtect As Long) As LongPtr
Private Declare Function VirtualFree Lib "kernel32" (ByVal lpAddress As LongPtr, ByVal dwSize As LongPtr, ByVal dwFreeType As Long) As Long
Private Declare Function SHGetFolderPathW Lib "shell32" (ByVal hwndOwner As LongPtr, ByVal nFolder As Long, ByVal hToken As LongPtr, ByVal dwFlags As Long, ByVal pszPath As LongPtr) As Long
Private Declare Function RtlComputeCrc32 Lib "ntdll" (ByVal dwInitial As Long, ByVal pData As LongPtr, ByVal iLen As Long) As Long
Private Declare Function FW_GetTickCount Lib "kernel32" Alias "GetTickCount" () As Long
Private Declare Sub FW_CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (Destination As Any, ByVal Source As LongPtr, ByVal Length As LongPtr)

Dim m_Error As Long               'FileError
Dim m_Client As ICopyClient       'the client during CopyFileExW (for its progress callback)
Dim m_Stopped As Boolean          'the client stopped CopyFileExW
Dim m_RootName() As String        'sector-size answers per volume root (CanUnbuffer)
Dim m_RootOK() As Boolean
Dim m_RootCount As Long
Dim m_First As FW_FINDDATA        'FindFirstFileExW gives the first entry already: kept for NextInFolder
Dim m_FirstOf As LongPtr          'the list it belongs to, 0 = none

'--- Errors ---

'The error number of the last procedure here that failed.
Public Function FileError() As Long
  FileError = m_Error
End Function

'Remembers Windows' error when Ok is False; returns Ok.
Private Function Done(ByVal Ok As Boolean) As Boolean
  If Ok = False Then m_Error = Err.LastDllError
  Done = Ok
End Function

'Windows' text for an error number, on one line.
Public Function ErrorText(ByVal ErrorNumber As Long) As String
  Dim b As String, n As Long
  b = String$(512, vbNullChar)
  n = FormatMessageW((FORMAT_MESSAGE_FROM_SYSTEM Or FORMAT_MESSAGE_IGNORE_INSERTS), 0, ErrorNumber, 0, StrPtr(b), 512, 0)
  If n > 0 Then ErrorText = Trim$(Replace$(Replace$(Left$(b, n), vbCr, " "), vbLf, " "))
End Function

'--- Paths ---

'A path the Unicode API takes beyond 260 characters: C:\x -> \\?\C:\x, \\server\share -> \\?\UNC\server\share.
'Expects a full path without "." or ".." parts.
Private Function LongPath(Path As String) As String
  If Left$(Path, 4) = "\\?\" Then
    LongPath = Path
  ElseIf Left$(Path, 2) = "\\" Then
    LongPath = ("\\?\UNC\" & Mid$(Path, 3))
  ElseIf Mid$(Path, 2, 1) = ":" Then
    LongPath = ("\\?\" & Path)
  Else
    LongPath = Path
  End If
End Function

'Path without "." and ".." parts, from the current folder when it is relative; "" when Windows can't take it.
Public Function FullPath(Path As String) As String
  Dim n As String, r As Long
  n = String$(32768, vbNullChar)
  r = GetFullPathNameW(StrPtr(Path), 32768, StrPtr(n), 0)
  If (r > 0) And (r < 32000) Then FullPath = Left$(n, r)
End Function

'Without the "\" at the end; a drive root keeps it.
Public Function StripSlash(Path As String) As String
  Dim p As String
  p = Trim$(Path)
  Do While (Len(p) > 3) And (Right$(p, 1) = "\")
    p = Left$(p, (Len(p) - 1))
  Loop
  StripSlash = p
End Function

'The name a source gets in its target: the last part of its path; a drive root D:\ as "D", a share
'\\server\share as "share".
Public Function ItemName(Path As String) As String
  Dim p As String
  p = Path
  If Right$(p, 1) = "\" Then p = Left$(p, (Len(p) - 1))
  If (Len(p) = 2) And (Mid$(p, 2, 1) = ":") Then
    ItemName = Left$(p, 1)
  Else
    ItemName = Mid$(p, (InStrRev(p, "\") + 1))
  End If
End Function

'The same file or folder, by how it is written.
Public Function SamePath(A As String, B As String) As Boolean
  SamePath = (StrComp(A, B, vbTextCompare) = 0)
End Function

'The length of a file name as the system counts it (at most 255).
Public Function NameLength(Name As String) As Long
  NameLength = Len(Name)
End Function

'The folder above Path, "" when Path is a root (or right below one: a root always exists).
Public Function FolderAbove(Path As String) As String
  Dim p As Long
  p = InStrRev(Path, "\")
  If p > 3 Then FolderAbove = Left$(Path, (p - 1))
End Function

'Is Text a valid target (owner, 2026-12-07: every source needs one before its job can start)? Any full
'Windows path: a drive and a folder below its root (C:\Backup, C:\, and C: as its root), a network share
'and below it (\\server\share\Backup), also with "/" or in the long form (\\?\C:\x, \\?\UNC\server\share).
'Not: a relative path or C:Backup (they depend on the current folder), names with < > : " | ? * or
'control characters, folder names that end in a space or a dot or are a device (CON, NUL, COM1, ...).
'Only how it is written is checked: the folder need not exist, nor its drive or share be there now.
'Normal: the path as the worker uses it ("/" as "\", "." and ".." parts resolved).
Public Function ValidTarget(Text As String, Optional Normal As String) As Boolean
  Dim p As String, n As String, k As Long, root As Long, parts() As String, i As Long, c As String
  Normal = ""
  p = Replace$(Trim$(Text), "/", "\")
  If UCase$(Left$(p, 8)) = "\\?\UNC\" Then
    p = ("\\" & Mid$(p, 9))
  ElseIf Left$(p, 4) = "\\?\" Then
    p = Mid$(p, 5)
  End If
  If Left$(p, 2) = "\\" Then
    k = InStr(3, p, "\")
    If k <= 3 Then Exit Function
    If (Mid$(p, 3, (k - 3)) = "?") Or (Mid$(p, 3, (k - 3)) = ".") Then Exit Function
    root = InStr((k + 1), p, "\")
    If root = 0 Then
      p = (p & "\")
      root = Len(p)
    End If
    If root = (k + 1) Then Exit Function
  Else
    c = UCase$(Left$(p, 1))
    If (c < "A") Or (c > "Z") Then Exit Function
    'A drive alone (C:) is its root (owner, 2026-12-07), not Windows' "current folder on C:".
    If Len(p) = 2 And (Mid$(p, 2, 1) = ":") Then p = (p & "\")
    If Mid$(p, 2, 2) <> ":\" Then Exit Function
  End If
  n = FullPath(p)
  If Len(n) = 0 Then Exit Function
  'A device name at the end (C:\CON) comes back as a device path (\\.\CON).
  If (Left$(n, 4) = "\\.\") Or (Left$(n, 4) = "\\?\") Then Exit Function
  If Left$(n, 2) = "\\" Then
    k = InStr(3, n, "\")
    If k <= 3 Then Exit Function
    root = InStr((k + 1), n, "\")
    If root = 0 Then
      n = (n & "\")
      root = Len(n)
    End If
    If NameOK(Mid$(n, 3, (k - 3)), False) = False Then Exit Function
    If NameOK(Mid$(n, (k + 1), (root - k - 1)), False) = False Then Exit Function
  Else
    If Mid$(n, 2, 2) <> ":\" Then Exit Function
    root = 3
  End If
  parts = Split(Mid$(n, (root + 1)), "\")
  For i = 0 To UBound(parts)
    If Len(parts(i)) = 0 Then
      If i < UBound(parts) Then Exit Function
    ElseIf NameOK(parts(i), True) = False Then
      Exit Function
    End If
  Next
  Normal = n
  ValidTarget = True
End Function

'One name in a path: a folder's (Folder), or a server's or share's.
Private Function NameOK(Name As String, ByVal Folder As Boolean) As Boolean
  Dim i As Long, ch As Long, b As String, p As Long
  If (Len(Name) = 0) Or (Len(Name) > 255) Then Exit Function
  For i = 1 To Len(Name)
    ch = AscW(Mid$(Name, i, 1))
    If (ch >= 0) And (ch < 32) Then Exit Function
    If InStr("<>:""|?*\/", ChrW$(ch)) > 0 Then Exit Function
  Next
  If Folder Then
    If (Right$(Name, 1) = " ") Or (Right$(Name, 1) = ".") Then Exit Function
    b = UCase$(Name)
    p = InStr(b, ".")
    If p > 0 Then b = Left$(b, (p - 1))
    b = RTrim$(b)
    Select Case b
      Case "CON", "PRN", "AUX", "NUL", "COM1", "COM2", "COM3", "COM4", "COM5", "COM6", "COM7", "COM8", "COM9", _
           "LPT1", "LPT2", "LPT3", "LPT4", "LPT5", "LPT6", "LPT7", "LPT8", "LPT9"
        Exit Function
    End Select
  End If
  NameOK = True
End Function

'The user's folder for programs' files, "" if unknown.
Public Function SettingsFolder() As String
  Dim s As String, p As Long
  s = String$(1024, vbNullChar)
  If SHGetFolderPathW(0, CSIDL_APPDATA, 0, 0, StrPtr(s)) <> 0 Then Exit Function
  p = InStr(s, vbNullChar)
  If p > 0 Then s = Left$(s, (p - 1))
  SettingsFolder = s
End Function

'--- What is there ---

Public Function GetFileInfo(Path As String, Info As FILE_INFO) As Boolean
  Dim d As FW_FILEDATA
  If Done(GetFileAttributesExW(StrPtr(LongPath(Path)), 0, d) <> 0) = False Then Exit Function
  Info.Attributes = d.Attributes
  Info.Size = SizeOf(d.SizeLow, d.SizeHigh)
  Info.Created = TimeOf(d.Created)
  Info.Accessed = TimeOf(d.Accessed)
  Info.Written = TimeOf(d.Written)
  GetFileInfo = True
End Function

'The FILE_ATTRIBUTE_* bits, or NO_ATTRIBUTES.
Public Function GetAttributes(Path As String) As Long
  GetAttributes = GetFileAttributesW(StrPtr(LongPath(Path)))
  If GetAttributes = NO_ATTRIBUTES Then m_Error = Err.LastDllError
End Function

'True if both paths lead to one file or folder (also through links, hard links, shares and other drive letters).
Public Function SameFile(A As String, B As String) As Boolean
  Dim ha As LongPtr, hb As LongPtr
  If SameText(A, B) Then      'some file systems have no numbers
    SameFile = True
    Exit Function
  End If
  ha = CreateFileW(StrPtr(LongPath(A)), 0, FILE_SHARE_ALL, 0, OPEN_EXISTING, FILE_FLAG_BACKUP_SEMANTICS, 0)
  If ha = NO_HANDLE Then Exit Function
  hb = CreateFileW(StrPtr(LongPath(B)), 0, FILE_SHARE_ALL, 0, OPEN_EXISTING, FILE_FLAG_BACKUP_SEMANTICS, 0)
  If hb <> NO_HANDLE Then
    SameFile = SameHandles(ha, hb)
    Call FW_CloseHandle(hb)
  End If
  Call FW_CloseHandle(ha)
End Function

'A text that is the same for every path to one file, "" if there is none. (The files of a cloned disk share theirs with the
'original's.)
Public Function FileId(Path As String) As String
  Dim h As LongPtr, i As FW_HANDLEDATA
  h = CreateFileW(StrPtr(LongPath(Path)), 0, FILE_SHARE_ALL, 0, OPEN_EXISTING, FILE_FLAG_BACKUP_SEMANTICS, 0)
  If h = NO_HANDLE Then Exit Function
  '(Not FILE_ID_INFO: a share may not have it, and its numbers are others.)
  If GetFileInformationByHandle(h, i) <> 0 Then
    If HasNumber(i) Then FileId = (i.VolumeSerial & " " & i.IndexLow & " " & i.IndexHigh)
  End If
  Call FW_CloseHandle(h)
End Function

'By volume and file number. The files of a cloned disk have the same numbers as the original's: the volumes' own names tell
'them apart (a share has none). A server that gives no numbers: by the final paths.
Private Function SameHandles(ByVal ha As LongPtr, ByVal hb As LongPtr) As Boolean
  Dim a As FW_FILEID, b As FW_FILEID, c As FW_HANDLEDATA, d As FW_HANDLEDATA, s As String, t As String
  If (GetFileInformationByHandleEx(ha, FILE_ID_INFO, a, LenB(a)) = 0) Or (GetFileInformationByHandleEx(hb, FILE_ID_INFO, b, LenB(b)) = 0) Then
    'Before Windows 8, and file systems without it: the old numbers, for both.
    Call GetFileInformationByHandle(ha, c)
    Call GetFileInformationByHandle(hb, d)
    If HasNumber(c) Or HasNumber(d) Then
      a.VolumeSerial = c.VolumeSerial
      a.Id1 = c.IndexLow
      a.Id2 = c.IndexHigh
      b.VolumeSerial = d.VolumeSerial
      b.Id1 = d.IndexLow
      b.Id2 = d.IndexHigh
    Else
      a.Id1 = 0
      a.Id2 = 0
      b = a
    End If
  End If
  If (a.VolumeSerial <> b.VolumeSerial) Or (a.Id1 <> b.Id1) Or (a.Id2 <> b.Id2) Then Exit Function
  If ((a.Id1 = 0) And (a.Id2 = 0)) Or ((a.Id1 = -1) And (a.Id2 = -1)) Then
    s = FinalPath(ha, VOLUME_NAME_DOS)
    SameHandles = ((Len(s) > 0) And SameText(s, FinalPath(hb, VOLUME_NAME_DOS)))
    Exit Function
  End If
  s = FinalPath(ha, VOLUME_NAME_GUID)
  t = FinalPath(hb, VOLUME_NAME_GUID)
  SameHandles = True
  If (Len(s) > 0) And (Len(t) > 0) Then SameHandles = (StrComp(Left$(s, InStr(s, "}")), Left$(t, InStr(t, "}")), vbTextCompare) = 0)
End Function

'The same path as written: upper and lower case A to Z are the same, nothing else is. (vbTextCompare takes more letters as the same
'than the file systems do.)
Private Function SameText(A As String, B As String) As Boolean
  Dim i As Long, c As Long, d As Long
  If Len(A) <> Len(B) Then Exit Function
  For i = 1 To Len(A)
    c = AscW(Mid$(A, i, 1))
    d = AscW(Mid$(B, i, 1))
    If c <> d Then
      If (c >= 97) And (c <= 122) Then c = (c - 32)
      If (d >= 97) And (d <= 122) Then d = (d - 32)
      If c <> d Then Exit Function
    End If
  Next
  SameText = True
End Function

'0 and -1 are not numbers of a file.
Private Function HasNumber(d As FW_HANDLEDATA) As Boolean
  HasNumber = (((d.IndexLow <> 0) Or (d.IndexHigh <> 0)) And ((d.IndexLow <> -1) Or (d.IndexHigh <> -1)))
End Function

Private Function FinalPath(ByVal h As LongPtr, ByVal Kind As Long) As String
  Dim s As String, n As Long
  s = String$(32768, vbNullChar)
  n = GetFinalPathNameByHandleW(h, StrPtr(s), 32767, Kind)
  If (n > 0) And (n < 32767) Then FinalPath = Left$(s, n)
End Function

'Windows: a link is moved and deleted as every other file, so nobody needs to know.
Public Function IsLink(Path As String) As Boolean
End Function

Public Function SetAttributes(Path As String, ByVal Attributes As Long) As Boolean
  SetAttributes = Done(SetFileAttributesW(StrPtr(LongPath(Path)), Attributes) <> 0)
End Function

'The attributes of the source (Info) on its finished copy; Reset: those of a new file.
Public Function CopyAttributes(Path As String, Info As FILE_INFO, ByVal Reset As Boolean) As Boolean
  Dim a As Long
  If Reset = False Then a = (Info.Attributes And (FILE_ATTRIBUTE_READONLY Or FILE_ATTRIBUTE_HIDDEN Or FILE_ATTRIBUTE_SYSTEM Or FILE_ATTRIBUTE_ARCHIVE Or FILE_ATTRIBUTE_NOT_CONTENT_INDEXED))
  If a = 0 Then
    CopyAttributes = True
    If (Info.Attributes And FILE_ATTRIBUTE_DIRECTORY) <> 0 Then Exit Function
    a = FILE_ATTRIBUTE_NORMAL
  End If
  CopyAttributes = SetAttributes(Path, a)
End Function

'Sets the times of a file or folder; the write time only WithWritten.
Public Function SetFileTimes(Path As String, Info As FILE_INFO, ByVal WithWritten As Boolean) As Boolean
  Dim h As LongPtr, w As LongPtr
  h = CreateFileW(StrPtr(LongPath(Path)), FILE_WRITE_ATTRIBUTES, FILE_SHARE_ALL, 0, OPEN_EXISTING, FILE_FLAG_BACKUP_SEMANTICS, 0)
  If Done(h <> NO_HANDLE) = False Then Exit Function
  If WithWritten Then w = VarPtr(Info.Written)
  SetFileTimes = Done(SetFileTime(h, VarPtr(Info.Created), VarPtr(Info.Accessed), w) <> 0)
  Call FW_CloseHandle(h)
End Function

'The bytes free for this user where Path (a file) is, raw. False if that can't be told.
Public Function GetFreeSpace(Path As String, Avail As Currency) As Boolean
  Dim total As Currency, allFree As Currency, p As String
  p = LongPath(Path)
  GetFreeSpace = Done(GetDiskFreeSpaceExW(StrPtr(Left$(p, InStrRev(p, "\"))), Avail, total, allFree) <> 0)
End Function

'--- Listing a folder ---

'Starts a list of the folder's entries (NextInFolder); NO_HANDLE when it can't be read.
Public Function OpenFolder(Path As String) As LongPtr
  Dim h As LongPtr
  h = FindFirstFileExW(StrPtr(LongPath(JoinPath(Path, "*"))), FIND_EX_INFO_BASIC, m_First, 0, 0, FIND_FIRST_EX_LARGE_FETCH)
  If Done(h <> NO_HANDLE) Then
    m_FirstOf = h
  ElseIf m_Error = ERR_NOT_FOUND Then
    h = 0       'an empty folder (a root without "." entries): a list without entries
    m_FirstOf = 0
  End If
  OpenFolder = h
End Function

'The next entry, without "." and "..". False at the end (FileError = 0) or when the folder can't be read on.
Public Function NextInFolder(ByVal hFolder As LongPtr, Name As String, Info As FILE_INFO) As Boolean
  Dim d As FW_FINDDATA, p As Long
  m_Error = 0
  If hFolder = 0 Then Exit Function
  Do
    If m_FirstOf = hFolder Then
      d = m_First
      m_FirstOf = 0
    ElseIf FindNextFileW(hFolder, d) = 0 Then
      m_Error = Err.LastDllError
      If m_Error = ERROR_NO_MORE_FILES Then m_Error = 0
      Exit Function
    End If
    Name = d.FileName
    p = InStr(Name, vbNullChar)
    If p > 0 Then Name = Left$(Name, (p - 1))
  Loop While (Name = ".") Or (Name = "..")
  Info.Attributes = d.Attributes
  Info.Size = SizeOf(d.SizeLow, d.SizeHigh)
  Info.Created = TimeOf(d.Created)
  Info.Accessed = TimeOf(d.Accessed)
  Info.Written = TimeOf(d.Written)
  NextInFolder = True
End Function

Public Sub CloseFolder(ByVal hFolder As LongPtr)
  If m_FirstOf = hFolder Then m_FirstOf = 0
  If (hFolder <> 0) And (hFolder <> NO_HANDLE) Then Call FindClose(hFolder)
End Sub

'--- Making, renaming and deleting ---

'Makes one folder; True also when it is there already. (Mode: only Linux.)
Public Function MakeOneFolder(Path As String, Optional ByVal Mode As Long = 0) As Boolean
  If Done(CreateDirectoryW(StrPtr(LongPath(Path)), 0) <> 0) Then
    MakeOneFolder = True
  ElseIf m_Error = ERROR_ALREADY_EXISTS Then
    MakeOneFolder = FolderExists(Path)
    m_Error = ERROR_ALREADY_EXISTS
  End If
End Function

Public Function RemoveOneFolder(Path As String) As Boolean
  RemoveOneFolder = Done(RemoveDirectoryW(StrPtr(LongPath(Path))) <> 0)
End Function

Public Function RemoveFile(Path As String) As Boolean
  RemoveFile = Done(DeleteFileW(StrPtr(LongPath(Path))) <> 0)
End Function

'Renames a file, on the same volume only (ERR_NOT_SAME_DEVICE). Replace: over a file that is there. ToDisk: returns when
'the rename is on the disk.
Public Function RenameFile(FromPath As String, ToPath As String, ByVal Replace As Boolean, Optional ByVal ToDisk As Boolean = False) As Boolean
  Dim fl As Long, h As LongPtr
  If Replace Then fl = MOVEFILE_REPLACE_EXISTING
  If ToDisk Then fl = (fl Or MOVEFILE_WRITE_THROUGH)
  RenameFile = Done(MoveFileExW(StrPtr(LongPath(FromPath)), StrPtr(LongPath(ToPath)), fl) <> 0)
  If RenameFile Or (Replace = False) Or (m_Error <> ERROR_ACCESS_DENIED) Then Exit Function
  'MoveFileExW tells "access denied" also when the old file is open in another program. Opening it for deleting tells the
  'real reason (as "in use by another process"); "access denied" is kept if that open works.
  h = CreateFileW(StrPtr(LongPath(ToPath)), DELETE_ACCESS, FILE_SHARE_ALL, 0, OPEN_EXISTING, 0, 0)
  If h <> NO_HANDLE Then
    Call FW_CloseHandle(h)
  ElseIf Err.LastDllError <> 0 Then
    m_Error = Err.LastDllError
  End If
End Function

'--- Reading and writing ---

'Opens a file for reading, shared for everything: nothing on it is created, changed or locked. Raw: unbuffered; where the
'volume refuses that (ERROR_INVALID_PARAMETER), buffered, and Raw becomes False.
Public Function OpenToRead(Path As String, Raw As Boolean) As LongPtr
  OpenToRead = OpenFile(Path, GENERIC_READ, FILE_SHARE_ALL, OPEN_EXISTING, FILE_FLAG_SEQUENTIAL_SCAN, Raw)
End Function

'Creates a file for writing, emptying one that is there. Raw as in OpenToRead.
Public Function OpenToWrite(Path As String, Raw As Boolean) As LongPtr
  OpenToWrite = OpenFile(Path, GENERIC_WRITE, FILE_SHARE_READWRITE, CREATE_ALWAYS, FILE_ATTRIBUTE_NORMAL, Raw)
End Function

Private Function OpenFile(Path As String, ByVal Access As Long, ByVal Share As Long, ByVal Create As Long, ByVal Flags As Long, Raw As Boolean) As LongPtr
  Dim h As LongPtr
  If Raw Then
    h = CreateFileW(StrPtr(LongPath(Path)), Access, Share, 0, Create, FILE_FLAG_NO_BUFFERING, 0)
    If Done(h <> NO_HANDLE) Or (m_Error <> ERROR_INVALID_PARAMETER) Then
      OpenFile = h
      Exit Function
    End If
    Raw = False
  End If
  h = CreateFileW(StrPtr(LongPath(Path)), Access, Share, 0, Create, Flags, 0)
  Call Done(h <> NO_HANDLE)
  OpenFile = h
End Function

'Adds a line to the end of a text file (Unicode), made when needed.
Public Function AppendLine(Path As String, Text As String) As Boolean
  Dim h As LongPtr, s As String, p As Currency, w As Long
  h = CreateFileW(StrPtr(LongPath(Path)), GENERIC_WRITE, FILE_SHARE_ALL, 0, OPEN_ALWAYS, FILE_ATTRIBUTE_NORMAL, 0)
  If Done(h <> NO_HANDLE) = False Then Exit Function
  Call SetFilePointerEx(h, 0, p, FILE_END)
  If p = 0 Then s = ChrW$(&HFEFF)
  s = (s & Text & vbCrLf)
  AppendLine = Done(WriteFile(h, StrPtr(s), (Len(s) * 2), w, 0) <> 0)
  Call FW_CloseHandle(h)
End Function

'Reads up to Length bytes at Offset (raw) into the memory at Address. Got < Length: the end of the file.
Public Function ReadAt(ByVal hFile As LongPtr, ByVal Offset As Currency, ByVal Address As LongPtr, ByVal Length As Long, Got As Long) As Boolean
  Dim p As Currency
  Got = 0
  If Done(SetFilePointerEx(hFile, Offset, p, FILE_BEGIN) <> 0) = False Then Exit Function
  ReadAt = Done(ReadFile(hFile, Address, Length, Got, 0) <> 0)
End Function

'Writes Length bytes at Offset (raw). A write that stops short without an error: the disk is full.
Public Function WriteAt(ByVal hFile As LongPtr, ByVal Offset As Currency, ByVal Address As LongPtr, ByVal Length As Long) As Boolean
  Dim p As Currency, w As Long
  If Done(SetFilePointerEx(hFile, Offset, p, FILE_BEGIN) <> 0) = False Then Exit Function
  If Done(WriteFile(hFile, Address, Length, w, 0) <> 0) = False Then Exit Function
  If w = Length Then WriteAt = True Else m_Error = ERR_DISK_FULL
End Function

'What small files left in the cache: Windows writes it, and tells the user itself when it can't.
Public Function FlushTarget(Folder As String) As Boolean
  FlushTarget = True
End Function

'Sets the end of a file that is being written. If the unbuffered handle refuses an unaligned end, it is done through a
'second, buffered handle.
Public Function SetFileEnd(ByVal hFile As LongPtr, Path As String, ByVal Size As Currency) As Boolean
  Dim h As LongPtr, p As Currency
  If SetFilePointerEx(hFile, Size, p, FILE_BEGIN) <> 0 Then
    If SetEndOfFile(hFile) <> 0 Then
      SetFileEnd = True
      Exit Function
    End If
  End If
  h = CreateFileW(StrPtr(LongPath(Path)), GENERIC_WRITE, FILE_SHARE_ALL, 0, OPEN_EXISTING, FILE_ATTRIBUTE_NORMAL, 0)
  If Done(h <> NO_HANDLE) = False Then Exit Function
  If Done(SetFilePointerEx(h, Size, p, FILE_BEGIN) <> 0) Then SetFileEnd = Done(SetEndOfFile(h) <> 0)
  Call FW_CloseHandle(h)
End Function

'After the last write: what the system still holds back must have reached the disk, if its errors would be lost otherwise.
'Windows tells the user itself when it can't write something, so only ToDisk (the source is deleted next) asks for it.
Public Function EndWriting(ByVal hFile As LongPtr, ByVal ToDisk As Boolean) As Boolean
  EndWriting = True
  If ToDisk = False Then Exit Function
  If Done(FlushFileBuffers(hFile) <> 0) = False Then EndWriting = ((m_Error = ERROR_INVALID_FUNCTION) Or (m_Error = ERROR_NOT_SUPPORTED))
End Function

'A finished file to the disk, with its folder entry. A read-only one is writable meanwhile (else it can't be opened for this).
Private Function FileToDisk(Path As String) As Boolean
  Dim h As LongPtr, a As Long, ro As Boolean
  a = GetAttributes(Path)
  If a <> NO_ATTRIBUTES Then ro = ((a And FILE_ATTRIBUTE_READONLY) <> 0)
  If ro Then Call SetAttributes(Path, (a And (Not FILE_ATTRIBUTE_READONLY)))
  h = CreateFileW(StrPtr(LongPath(Path)), GENERIC_WRITE, FILE_SHARE_ALL, 0, OPEN_EXISTING, 0, 0)
  If Done(h <> NO_HANDLE) Then
    FileToDisk = EndWriting(h, True)
    Call FW_CloseHandle(h)
  End If
  If ro Then Call SetAttributes(Path, a)
End Function

'Linux needs this; here the file's own flush does it.
Public Sub FolderToDisk(Path As String)
End Sub

'False if a handle can't be used any more (its drive was unplugged, even if it is back now).
Public Function HandleWorks(ByVal hFile As LongPtr, Path As String) As Boolean
  Dim n As Currency
  If hFile = NO_HANDLE Then Exit Function
  HandleWorks = (GetFileSizeEx(hFile, n) <> 0)
End Function

'Closes a file; NO_HANDLE is ignored. FileError keeps what it was.
Public Sub CloseFile(ByVal hFile As LongPtr)
  If hFile <> NO_HANDLE Then Call FW_CloseHandle(hFile)
End Sub

'--- The system's own copy, for small files ---

'CopyFileExW; ToDisk: written past the cache (its streams too), and on the disk when it returns. Returns COPYRESULT_DONE, COPYRESULT_STOPPED (the client stopped it), or -1 if it failed (the own engine then
'tries the file, and asks its errors).
Public Function CopyWithSystem(FromPath As String, ToPath As String, Client As ICopyClient, ByVal ToDisk As Boolean) As Long
  Dim ok As Boolean, fl As Long
  If ToDisk Then fl = COPY_FILE_NO_BUFFERING
  Set m_Client = Client
  m_Stopped = False
  ok = Done(CopyFileExW(StrPtr(LongPath(FromPath)), StrPtr(LongPath(ToPath)), AddressOf CopyFileProgress, 0, 0, fl) <> 0)
  If ok And ToDisk Then
    ok = FileToDisk(ToPath)
    If ok = False Then
      Call SetAttributes(ToPath, FILE_ATTRIBUTE_NORMAL)      'else the own engine can't replace it
      Call RemoveFile(ToPath)
    End If
  End If
  Set m_Client = Nothing
  If ok Then
    CopyWithSystem = COPYRESULT_DONE
  ElseIf m_Stopped Or (m_Error = ERROR_REQUEST_ABORTED) Then
    Call RemoveFile(ToPath)
    CopyWithSystem = COPYRESULT_STOPPED
  Else
    CopyWithSystem = -1
  End If
End Function

'CopyFileExW's progress routine (called on this thread, inside CopyFileExW).
Public Function CopyFileProgress(ByVal TotalFileSize As Currency, ByVal TotalBytesTransferred As Currency, ByVal StreamSize As Currency, ByVal StreamBytesTransferred As Currency, ByVal StreamNumber As Long, ByVal CallbackReason As Long, ByVal hSourceFile As LongPtr, ByVal hDestinationFile As LongPtr, ByVal lpData As LongPtr) As Long
  On Error Resume Next
  If m_Client Is Nothing Then Exit Function
  If m_Client.CopyProgress(TotalBytesTransferred) = False Then
    m_Stopped = True
    CopyFileProgress = PROGRESS_CANCEL
  End If
End Function

'--- Unbuffered I/O, memory, checksums ---

'True if unbuffered I/O works on Path's volume: its sector size divides ALIGN_SIZE. Asked once per volume.
Public Function CanUnbuffer(Path As String) As Boolean
  Dim root As String, i As Long, perCluster As Long, bps As Long, fc As Long, tc As Long, ok As Boolean
  root = VolumeRoot(Path)
  For i = 0 To (m_RootCount - 1)
    If StrComp(m_RootName(i), root, vbTextCompare) = 0 Then
      CanUnbuffer = m_RootOK(i)
      Exit Function
    End If
  Next
  If Len(root) > 0 Then
    If GetDiskFreeSpaceW(StrPtr(root), perCluster, bps, fc, tc) <> 0 Then ok = ((bps > 0) And (bps <= ALIGN_SIZE) And ((ALIGN_SIZE Mod bps) = 0))
  End If
  ReDim Preserve m_RootName(0 To m_RootCount)
  ReDim Preserve m_RootOK(0 To m_RootCount)
  m_RootName(m_RootCount) = root
  m_RootOK(m_RootCount) = ok
  m_RootCount = (m_RootCount + 1)
  CanUnbuffer = ok
End Function

'C:\x\y -> C:\ ; \\server\share\x -> \\server\share\ (also from \\?\ forms); "" if unknown.
Private Function VolumeRoot(Path As String) As String
  Dim p As String, i As Long, j As Long
  p = Path
  If Left$(p, 8) = "\\?\UNC\" Then
    p = ("\\" & Mid$(p, 9))
  ElseIf Left$(p, 4) = "\\?\" Then
    p = Mid$(p, 5)
  End If
  If Mid$(p, 2, 1) = ":" Then
    VolumeRoot = (Left$(p, 2) & "\")
  ElseIf Left$(p, 2) = "\\" Then
    i = InStr(3, p, "\")
    If i = 0 Then Exit Function
    j = InStr((i + 1), p, "\")
    If j = 0 Then VolumeRoot = (p & "\") Else VolumeRoot = Left$(p, j)
  End If
End Function

'Page-aligned memory for the copy's blocks (unbuffered I/O needs that), or 0.
Public Function AllocBlock(ByVal Size As Long) As LongPtr
  AllocBlock = VirtualAlloc(0, Size, (MEM_COMMIT Or MEM_RESERVE), PAGE_READWRITE)
End Function

Public Sub FreeBlock(ByVal Address As LongPtr, ByVal Size As Long)
  If Address <> 0 Then Call VirtualFree(Address, 0, MEM_RELEASE)
End Sub

'True: SystemCrc works here.
Public Function HasSystemCrc() As Boolean
  HasSystemCrc = True
End Function

'CRC-32 (the one of ZIP) of Length bytes at Address, going on from Crc.
Public Function SystemCrc(ByVal Crc As Long, ByVal Address As LongPtr, ByVal Length As Long) As Long
  SystemCrc = RtlComputeCrc32(Crc, Address, Length)
End Function

Public Sub CopyFromMemory(Buffer() As Byte, ByVal Address As LongPtr, ByVal Length As Long)
  FW_CopyMemory Buffer(0), Address, Length
End Sub

'Milliseconds, from any start (it wraps around).
Public Function TickCount() As Long
  TickCount = FW_GetTickCount()
End Function

'--- Private helpers ---

Private Function SizeOf(ByVal Low As Long, ByVal High As Long) As Currency
  Dim l As FW_LONGS, c As FW_CUR
  l.Low = Low
  l.High = High
  LSet c = l
  SizeOf = c.Value
End Function

Private Function TimeOf(t As FW_TIME) As LongLong
  Dim v As FW_TIME64
  LSet v = t
  TimeOf = v.Value
End Function
