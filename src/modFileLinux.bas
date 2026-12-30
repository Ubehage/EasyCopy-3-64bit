Attribute VB_Name = "modFileLinux"
Option Explicit

'Files and folders on Linux (modFile.bas has the rules). modFileWindows.bas has the same public procedures.
'
'  - A symbolic link to a file counts as that file (its data is copied); one to a folder is a folder, which is not followed.
'    A listed folder shows both with FILE_ATTRIBUTE_REPARSE_POINT. A link whose target is gone is a file that can't be opened.
'  - Devices, pipes and sockets can't be opened here (ERR_SPECIAL_FILE): reading one could wait forever.
'  - "Read-only" is: nobody may write. The permissions are copied with the attributes (Mode), but not "set user ID" and
'    the like: the copy may have another owner.
'  - File names are bytes. Those that are not UTF-8 keep their odd bytes as &HDC80 to &HDCFF in a String, and get them
'    back (PathPtr), so such files are copied too.
'  - Big files bypass the cache (O_DIRECT) where the file system can do that. Where it can't, each block is brought to
'    the disk as it is written (WriteAt), so an error comes with its own block and the progress is real.

Public Const PATH_SEP As String = "/"
Public Const ERR_NOT_FOUND As Long = 2           'ENOENT
Public Const ERR_NO_MEMORY As Long = 12          'ENOMEM
Public Const ERR_DISK_FULL As Long = 28          'ENOSPC
Public Const ERR_NOT_SAME_DEVICE As Long = 18    'EXDEV
Public Const ERR_DIR_NOT_EMPTY As Long = 39      'ENOTEMPTY
Public Const ERR_PAST_END As Long = 100001       'own numbers (ErrorText): the file is shorter than it was
Public Const ERR_SPECIAL_FILE As Long = 100002
Public Const LINKS_ARE_FILES As Boolean = True          'links to files are copied as those files (modRun: before the files)
Public Const DELETE_NEEDS_WRITABLE As Boolean = False   'a read-only file or folder can be deleted as it is

Private Const EPERM As Long = 1
Private Const EINTR As Long = 4
Private Const EACCES As Long = 13
Private Const EEXIST As Long = 17
Private Const EINVAL As Long = 22
Private Const ENOSYS As Long = 38
Private Const EOPNOTSUPP As Long = 95
Private Const AT_FDCWD As Long = -100
Private Const AT_SYMLINK_NOFOLLOW As Long = &H100
Private Const AT_EMPTY_PATH As Long = &H1000
Private Const STATX_USED As Long = &HFFF         'the basic fields and the birth time
Private Const O_WRONLY As Long = &H1
Private Const O_CREAT As Long = &H40
Private Const O_TRUNC As Long = &H200
Private Const O_APPEND As Long = &H400
Private Const O_DIRECT As Long = &H4000
Private Const O_NOFOLLOW As Long = &H20000
Private Const O_USUAL As Long = &H80900          'O_CLOEXEC, O_NOCTTY, O_NONBLOCK (opening a pipe must not wait)
Private Const F_GETFL As Long = 3
Private Const F_SETFL As Long = 4
Private Const FADV_SEQUENTIAL As Long = 2
Private Const FADV_DONTNEED As Long = 4
Private Const SYNC_RANGE_ALL As Long = 7         'wait before, write, wait after
Private Const RENAME_NOREPLACE As Long = 1
Private Const UTIME_OMIT As Long = 1073741822
Private Const KIND_MASK As Long = &HF000&        'st_mode
Private Const KIND_FOLDER As Long = &H4000&
Private Const KIND_FILE As Long = &H8000&
Private Const KIND_LINK As Long = &HA000&
Private Const MODE_ALL As Long = &H1FF           'rwxrwxrwx
Private Const MODE_WRITE As Long = &H92          '-w--w--w-
Private Const MODE_OWNERWRITE As Long = &H80
Private Const MODE_OWNER As Long = &H1C0         'rwx------
Private Const MODE_NEWFILE As Long = &H1B6       'rw-rw-rw-, before the umask
Private Const MODE_PRIVATE As Long = &H180       'rw------- while a copy is written
Private Const SECONDS_1601 As LongLong = 11644473600^   'from 1601 to 1970
Private Const TICKS_SECOND As LongLong = 10000000^
Private Const SMALL_BUFFER As Long = 262144      'CopyWithSystem
Private Const DIRENT_KIND As Long = 18           'struct dirent: d_type, d_name
Private Const DIRENT_NAME As Long = 19

Private Type FL_STAT               'struct statx, 256 bytes
  Mask As Long
  BlockSize As Long
  Attributes As LongLong
  Links As Long
  Uid As Long
  Gid As Long
  Mode As Integer
  Spare0 As Integer
  Inode As LongLong
  Size As LongLong
  Blocks As LongLong
  AttributesMask As LongLong
  ASec As LongLong
  ANsec As Long
  ASpare As Long
  BSec As LongLong
  BNsec As Long
  BSpare As Long
  CSec As LongLong
  CNsec As Long
  CSpare As Long
  MSec As LongLong
  MNsec As Long
  MSpare As Long
  RdevMajor As Long
  RdevMinor As Long
  DevMajor As Long
  DevMinor As Long
  Spare1(0 To 13) As LongLong
End Type

Private Type FL_STATVFS            'struct statvfs
  BSize As LongLong
  FrSize As LongLong
  Blocks As LongLong
  BFree As LongLong
  BAvail As LongLong
  Spare(0 To 10) As LongLong
End Type

Private Type FL_64
  Value As LongLong
End Type

Private Type FL_CUR
  Value As Currency
End Type

Private Type FL_LONGS
  Low As Long
  High As Long
End Type

Private Declare Function c_open Lib "libc.so.6" Alias "open" (ByVal Path As LongPtr, ByVal Flags As Long, ByVal Mode As Long) As Long
Private Declare Function c_close Lib "libc.so.6" Alias "close" (ByVal Fd As Long) As Long
Private Declare Function c_pread Lib "libc.so.6" Alias "pread" (ByVal Fd As Long, ByVal Buffer As LongPtr, ByVal Count As LongPtr, ByVal Offset As LongLong) As LongPtr
Private Declare Function c_pwrite Lib "libc.so.6" Alias "pwrite" (ByVal Fd As Long, ByVal Buffer As LongPtr, ByVal Count As LongPtr, ByVal Offset As LongLong) As LongPtr
Private Declare Function c_write Lib "libc.so.6" Alias "write" (ByVal Fd As Long, ByVal Buffer As LongPtr, ByVal Count As LongPtr) As LongPtr
Private Declare Function c_ftruncate Lib "libc.so.6" Alias "ftruncate" (ByVal Fd As Long, ByVal Length As LongLong) As Long
Private Declare Function c_fsync Lib "libc.so.6" Alias "fsync" (ByVal Fd As Long) As Long
Private Declare Function c_syncfs Lib "libc.so.6" Alias "syncfs" (ByVal Fd As Long) As Long
Private Declare Function c_sync_file_range Lib "libc.so.6" Alias "sync_file_range" (ByVal Fd As Long, ByVal Offset As LongLong, ByVal Count As LongLong, ByVal Flags As Long) As Long
Private Declare Function c_posix_fadvise Lib "libc.so.6" Alias "posix_fadvise" (ByVal Fd As Long, ByVal Offset As LongLong, ByVal Length As LongLong, ByVal Advice As Long) As Long
Private Declare Function c_fcntl Lib "libc.so.6" Alias "fcntl" (ByVal Fd As Long, ByVal Cmd As Long, ByVal Arg As LongPtr) As Long
Private Declare Function c_statx Lib "libc.so.6" Alias "statx" (ByVal DirFd As Long, ByVal Path As LongPtr, ByVal Flags As Long, ByVal Mask As Long, Buffer As FL_STAT) As Long
Private Declare Function c_statvfs Lib "libc.so.6" Alias "statvfs" (ByVal Path As LongPtr, Buffer As FL_STATVFS) As Long
Private Declare Function c_chmod Lib "libc.so.6" Alias "chmod" (ByVal Path As LongPtr, ByVal Mode As Long) As Long
Private Declare Function c_umask Lib "libc.so.6" Alias "umask" (ByVal Mask As Long) As Long
Private Declare Function c_geteuid Lib "libc.so.6" Alias "geteuid" () As Long
Private Declare Function c_utimensat Lib "libc.so.6" Alias "utimensat" (ByVal DirFd As Long, ByVal Path As LongPtr, ByVal Times As LongPtr, ByVal Flags As Long) As Long
Private Declare Function c_unlink Lib "libc.so.6" Alias "unlink" (ByVal Path As LongPtr) As Long
Private Declare Function c_mkdir Lib "libc.so.6" Alias "mkdir" (ByVal Path As LongPtr, ByVal Mode As Long) As Long
Private Declare Function c_rmdir Lib "libc.so.6" Alias "rmdir" (ByVal Path As LongPtr) As Long
Private Declare Function c_rename Lib "libc.so.6" Alias "rename" (ByVal Path As LongPtr, ByVal NewPath As LongPtr) As Long
Private Declare Function c_renameat2 Lib "libc.so.6" Alias "renameat2" (ByVal DirFd As Long, ByVal Path As LongPtr, ByVal NewDirFd As Long, ByVal NewPath As LongPtr, ByVal Flags As Long) As Long
Private Declare Function c_opendir Lib "libc.so.6" Alias "opendir" (ByVal Path As LongPtr) As LongPtr
Private Declare Function c_readdir Lib "libc.so.6" Alias "readdir" (ByVal Folder As LongPtr) As LongPtr
Private Declare Function c_closedir Lib "libc.so.6" Alias "closedir" (ByVal Folder As LongPtr) As Long
Private Declare Function c_dirfd Lib "libc.so.6" Alias "dirfd" (ByVal Folder As LongPtr) As Long
Private Declare Function c_errno Lib "libc.so.6" Alias "__errno_location" () As LongPtr
Private Declare Function c_strerror Lib "libc.so.6" Alias "strerror" (ByVal Number As Long) As LongPtr
Private Declare Function c_strlen Lib "libc.so.6" Alias "strlen" (ByVal Text As LongPtr) As LongPtr
Private Declare Function c_memcpy Lib "libc.so.6" Alias "memcpy" (Target As Any, ByVal Source As LongPtr, ByVal Length As LongPtr) As LongPtr
Private Declare Function c_mmap Lib "libc.so.6" Alias "mmap" (ByVal Address As LongPtr, ByVal Length As LongPtr, ByVal Prot As Long, ByVal Flags As Long, ByVal Fd As Long, ByVal Offset As LongLong) As LongPtr
Private Declare Function c_munmap Lib "libc.so.6" Alias "munmap" (ByVal Address As LongPtr, ByVal Length As LongPtr) As Long
Private Declare Function c_memset Lib "libc.so.6" Alias "memset" (ByVal Target As LongPtr, ByVal Value As Long, ByVal Length As LongPtr) As LongPtr
Private Declare Function c_localtime_r Lib "libc.so.6" Alias "localtime_r" (ByVal Time As LongPtr, ByVal Result As LongPtr) As LongPtr
Private Declare Function c_clock_gettime Lib "libc.so.6" Alias "clock_gettime" (ByVal Clock As Long, ByVal Time As LongPtr) As Long
Private Declare Function z_crc32 Lib "libz.so.1" Alias "crc32" (ByVal Crc As LongLong, ByVal Buffer As LongPtr, ByVal Length As Long) As LongLong

Dim m_Error As Long               'FileError
Dim m_Path1() As Byte             'PathPtr: the path in the system's bytes
Dim m_Path2() As Byte
Dim m_NewMode As Long             'the permissions of a new file (umask), 0 = not asked yet
Dim m_Small() As Byte             'CopyWithSystem's buffer
Dim m_CrcState As Long            '0 = not tried, 1 = zlib is there, 2 = not

'--- Errors ---

'The error number of the last procedure here that failed.
Public Function FileError() As Long
  FileError = m_Error
End Function

'Remembers errno when Ok is False; returns Ok.
Private Function Done(ByVal Ok As Boolean) As Boolean
  If Ok = False Then m_Error = Err.LastDllError
  Done = Ok
End Function

'The system's text for an error number.
Public Function ErrorText(ByVal ErrorNumber As Long) As String
  Select Case ErrorNumber
    Case ERR_PAST_END: ErrorText = "The file is shorter than it was written"
    Case ERR_SPECIAL_FILE: ErrorText = "Not an ordinary file (a device, a pipe or a socket)"
    Case Else: ErrorText = TextAt(c_strerror(ErrorNumber))
  End Select
End Function

'--- Names as bytes ---

'The address of Path as the system's bytes: UTF-8, with a zero at the end. It holds until the next call (Second: the
'other of two paths in one call).
Private Function PathPtr(Path As String, Optional ByVal Second As Boolean = False) As LongPtr
  If Second Then
    BytesOf Path, m_Path2
    PathPtr = VarPtr(m_Path2(0))
  Else
    BytesOf Path, m_Path1
    PathPtr = VarPtr(m_Path1(0))
  End If
End Function

'Text as UTF-8 with a zero at the end; returns the number of bytes before that. &HDC80 to &HDCFF alone is an odd byte of a
'file name (TextOf). (Also for the other Linux modules.)
Public Function BytesOf(Text As String, Bytes() As Byte) As Long
  Dim i As Long, n As Long, c As Long, d As Long, k As Long
  k = Len(Text)
  ReDim Bytes(0 To (k * 3))
  i = 1
  Do While i <= k
    c = (AscW(Mid$(Text, i, 1)) And &HFFFF&)
    i = (i + 1)
    If (c >= &HD800&) And (c < &HDC00&) And (i <= k) Then
      d = (AscW(Mid$(Text, i, 1)) And &HFFFF&)
      If (d >= &HDC00&) And (d < &HE000&) Then
        c = (&H10000 + ((c - &HD800&) * &H400&) + (d - &HDC00&))
        i = (i + 1)
      End If
    End If
    If c < &H80 Then
      Bytes(n) = c
      n = (n + 1)
    ElseIf c < &H800 Then
      Bytes(n) = (&HC0 Or (c \ &H40))
      Bytes(n + 1) = (&H80 Or (c And &H3F))
      n = (n + 2)
    ElseIf (c >= &HDC80&) And (c <= &HDCFF&) Then
      Bytes(n) = (c And &HFF)
      n = (n + 1)
    ElseIf c < &H10000 Then
      Bytes(n) = (&HE0 Or (c \ &H1000))
      Bytes(n + 1) = (&H80 Or ((c \ &H40) And &H3F))
      Bytes(n + 2) = (&H80 Or (c And &H3F))
      n = (n + 3)
    Else
      Bytes(n) = (&HF0 Or (c \ &H40000))
      Bytes(n + 1) = (&H80 Or ((c \ &H1000) And &H3F))
      Bytes(n + 2) = (&H80 Or ((c \ &H40) And &H3F))
      Bytes(n + 3) = (&H80 Or (c And &H3F))
      n = (n + 4)
    End If
  Loop
  Bytes(n) = 0
  BytesOf = n
End Function

'The text at an address, up to its zero byte (also for modProcessLinux).
Public Function TextAt(ByVal Address As LongPtr) As String
  Dim b() As Byte, n As Long
  If Address = 0 Then Exit Function
  n = CLng(c_strlen(Address))
  If n = 0 Then Exit Function
  ReDim b(0 To (n - 1))
  Call c_memcpy(b(0), Address, n)
  TextAt = TextOf(b, n)
End Function

'UTF-8 as a String; a byte that is not UTF-8 becomes &HDC00 + the byte.
Private Function TextOf(Bytes() As Byte, ByVal Count As Long) As String
  Dim u() As Byte, i As Long, n As Long, c As Long, more As Long, least As Long, k As Long, ok As Boolean, v As Long
  ReDim u(0 To ((Count * 2) - 1))
  Do While i < Count
    c = Bytes(i)
    more = 0
    If c < &H80 Then
      v = c
      ok = True
    Else
      ok = False
      If (c >= &HC2) And (c < &HE0) Then
        more = 1
        v = (c And &H1F)
        least = &H80
      ElseIf (c >= &HE0) And (c < &HF0) Then
        more = 2
        v = (c And &HF)
        least = &H800
      ElseIf (c >= &HF0) And (c < &HF5) Then
        more = 3
        v = (c And &H7)
        least = &H10000
      End If
      If (more > 0) And ((i + more) < Count) Then
        ok = True
        For k = 1 To more
          If (Bytes(i + k) And &HC0) <> &H80 Then
            ok = False
            Exit For
          End If
          v = ((v * &H40) Or (Bytes(i + k) And &H3F))
        Next
        If ok Then ok = ((v >= least) And (v <= &H10FFFF) And ((v < &HD800&) Or (v > &HDFFF&)))
      End If
    End If
    If ok = False Then
      v = (&HDC00& + c)
      more = 0
    End If
    If v >= &H10000 Then
      v = (v - &H10000)
      PutUnit u, n, (&HD800& + (v \ &H400))
      PutUnit u, n, (&HDC00& + (v And &H3FF))
    Else
      PutUnit u, n, v
    End If
    i = (i + 1 + more)
  Loop
  TextOf = Left$(CStr(u), n)
End Function

Private Sub PutUnit(Units() As Byte, Count As Long, ByVal Value As Long)
  Units(Count * 2) = (Value And &HFF)
  Units((Count * 2) + 1) = ((Value \ &H100) And &HFF)
  Count = (Count + 1)
End Sub

'--- Paths ---

'Path without "." and ".." parts and double "/", from the current folder when it is relative.
Public Function FullPath(Path As String) As String
  Dim p() As String, i As Long, s As String, k As Long
  If Left$(Path, 1) = "/" Then p = Split(Path, "/") Else p = Split((CurDir$ & "/" & Path), "/")
  For i = 0 To UBound(p)
    If p(i) = ".." Then
      k = InStrRev(s, "/")
      If k > 0 Then s = Left$(s, (k - 1))
    ElseIf (Len(p(i)) > 0) And (p(i) <> ".") Then
      s = (s & "/" & p(i))
    End If
  Next
  If Len(s) = 0 Then FullPath = "/" Else FullPath = s
End Function

'Without the "/" at the end; the root keeps it. (Spaces at the ends may belong to the name: they stay.)
Public Function StripSlash(Path As String) As String
  Dim p As String
  p = Path
  Do While (Len(p) > 1) And (Right$(p, 1) = "/")
    p = Left$(p, (Len(p) - 1))
  Loop
  StripSlash = p
End Function

'The name a source gets in its target: the last part of its path; the root as "root".
Public Function ItemName(Path As String) As String
  Dim p As String
  p = StripSlash(Path)
  If p = "/" Then ItemName = "root" Else ItemName = Mid$(p, (InStrRev(p, "/") + 1))
End Function

'The folder above Path, "" when Path is the root (or right below it: the root always exists).
Public Function FolderAbove(Path As String) As String
  Dim p As Long
  p = InStrRev(Path, "/")
  If p > 1 Then FolderAbove = Left$(Path, (p - 1))
End Function

'The same file or folder, by how it is written.
Public Function SamePath(A As String, B As String) As Boolean
  SamePath = (StrComp(A, B, vbBinaryCompare) = 0)
End Function

'The length of a file name as the system counts it (at most 255): in bytes.
Public Function NameLength(Name As String) As Long
  Dim b() As Byte
  NameLength = BytesOf(Name, b)
End Function

'Is Text a valid target (every source needs one before its job can start)? Any full path. Not: a relative path (it depends
'on the current folder), names over 255 bytes. Only how it is written is checked: the folder need not exist.
'Normal: the path as the worker uses it ("." and ".." parts resolved). A space at the end belongs to the name.
Public Function ValidTarget(Text As String, Optional Normal As String) As Boolean
  Dim p As String, parts() As String, i As Long
  Normal = ""
  p = LTrim$(Text)
  If Left$(p, 1) <> "/" Then Exit Function
  If InStr(p, vbNullChar) > 0 Then Exit Function
  p = FullPath(p)
  parts = Split(p, "/")
  For i = 0 To UBound(parts)
    If NameLength(parts(i)) > 255 Then Exit Function
  Next
  Normal = p
  ValidTarget = True
End Function

'The user's folder for programs' files, "" if unknown.
Public Function SettingsFolder() As String
  Dim s As String
  s = Environ$("XDG_CONFIG_HOME")
  If Left$(s, 1) <> "/" Then
    s = Environ$("HOME")
    If Left$(s, 1) <> "/" Then Exit Function
    s = JoinPath(s, ".config")
    Call MakeOneFolder(s)
  End If
  SettingsFolder = s
End Function

'--- What is there ---

Public Function GetFileInfo(Path As String, Info As FILE_INFO) As Boolean
  Dim s As FL_STAT
  If Done(c_statx(AT_FDCWD, PathPtr(Path), 0, STATX_USED, s) = 0) = False Then Exit Function
  InfoOf s, Info
  GetFileInfo = True
End Function

'The FILE_ATTRIBUTE_* bits, or NO_ATTRIBUTES.
Public Function GetAttributes(Path As String) As Long
  Dim i As FILE_INFO
  If GetFileInfo(Path, i) Then GetAttributes = i.Attributes Else GetAttributes = NO_ATTRIBUTES
End Function

'A text that is the same for every path to one file, "" if there is none.
Public Function FileId(Path As String) As String
  Dim s As FL_STAT
  If c_statx(AT_FDCWD, PathPtr(Path), 0, STATX_USED, s) = 0 Then FileId = (s.DevMajor & " " & s.DevMinor & " " & s.Inode)
End Function

'True if both paths lead to one file or folder (also through links, hard links and other mounts).
Public Function SameFile(A As String, B As String) As Boolean
  Dim s As FL_STAT, t As FL_STAT
  If c_statx(AT_FDCWD, PathPtr(A), 0, STATX_USED, s) <> 0 Then Exit Function
  If c_statx(AT_FDCWD, PathPtr(B), 0, STATX_USED, t) <> 0 Then Exit Function
  SameFile = ((s.Inode = t.Inode) And (s.DevMajor = t.DevMajor) And (s.DevMinor = t.DevMinor))
End Function

'True if the path itself is a symbolic link.
Public Function IsLink(Path As String) As Boolean
  Dim s As FL_STAT
  If c_statx(AT_FDCWD, PathPtr(Path), AT_SYMLINK_NOFOLLOW, STATX_USED, s) = 0 Then IsLink = ((s.Mode And KIND_MASK) = KIND_LINK)
End Function

'Only "read-only" can be set or taken away. A link is left alone: its file is not meant.
Public Function SetAttributes(Path As String, ByVal Attributes As Long) As Boolean
  Dim s As FL_STAT, m As Long, w As Long
  If Done(c_statx(AT_FDCWD, PathPtr(Path), AT_SYMLINK_NOFOLLOW, STATX_USED, s) = 0) = False Then Exit Function
  m = (s.Mode And &HFFF&)
  w = m
  If (Attributes And FILE_ATTRIBUTE_READONLY) <> 0 Then
    w = (m And (Not MODE_WRITE))
  ElseIf (m And MODE_WRITE) = 0 Then
    w = (m Or MODE_OWNERWRITE)
  End If
  If (w = m) Or ((s.Mode And KIND_MASK) = KIND_LINK) Then SetAttributes = True Else SetAttributes = Done(c_chmod(PathPtr(Path), w) = 0)
End Function

'The permissions of the source (Info) on its finished copy; Reset: those of a new file. A file system without permissions
'(a USB stick with FAT) refuses that for a file of our own: nothing is lost, so it is no error.
Public Function CopyAttributes(Path As String, Info As FILE_INFO, ByVal Reset As Boolean) As Boolean
  Dim s As FL_STAT, m As Long
  If Reset Then
    If (Info.Attributes And FILE_ATTRIBUTE_DIRECTORY) <> 0 Then
      CopyAttributes = True
      Exit Function
    End If
    m = NewFileMode()
  Else
    m = (Info.Mode And MODE_ALL)
  End If
  If Done(c_chmod(PathPtr(Path), m) = 0) Then
    CopyAttributes = True
  ElseIf (m_Error = EPERM) Or (m_Error = EOPNOTSUPP) Then
    If c_statx(AT_FDCWD, PathPtr(Path), 0, STATX_USED, s) = 0 Then CopyAttributes = (s.Uid = c_geteuid())
  End If
End Function

'What a new file's permissions are: rw-rw-rw- without the umask.
Private Function NewFileMode() As Long
  Dim u As Long
  If m_NewMode = 0 Then
    u = c_umask(&H3F)
    Call c_umask(u)
    m_NewMode = ((MODE_NEWFILE And (Not u)) Or MODE_OWNERWRITE)
  End If
  NewFileMode = m_NewMode
End Function

'Sets the times of a file or folder; the write time only WithWritten. (Linux does not let the time of creation be set.)
Public Function SetFileTimes(Path As String, Info As FILE_INFO, ByVal WithWritten As Boolean) As Boolean
  Dim t(0 To 3) As LongLong
  t(0) = ((Info.Accessed \ TICKS_SECOND) - SECONDS_1601)
  t(1) = ((Info.Accessed Mod TICKS_SECOND) * 100)
  t(2) = ((Info.Written \ TICKS_SECOND) - SECONDS_1601)
  If WithWritten Then t(3) = ((Info.Written Mod TICKS_SECOND) * 100) Else t(3) = UTIME_OMIT
  SetFileTimes = Done(c_utimensat(AT_FDCWD, PathPtr(Path), VarPtr(t(0)), 0) = 0)
End Function

'The bytes free for this user where Path (a file) is, raw. False if that can't be told.
Public Function GetFreeSpace(Path As String, Avail As Currency) As Boolean
  Dim v As FL_STATVFS, f As String
  f = FolderAbove(Path)
  If Len(f) = 0 Then f = "/"
  If Done(c_statvfs(PathPtr(f), v) = 0) = False Then Exit Function
  Avail = RawOf(v.BAvail * v.FrSize)
  GetFreeSpace = True
End Function

'A time of FILE_INFO as local date and time (frmBrowse).
Public Function LocalTime(ByVal Value As LongLong) As Date
  Dim t As LongLong, d(0 To 15) As Long
  t = ((Value \ TICKS_SECOND) - SECONDS_1601)
  If c_localtime_r(VarPtr(t), VarPtr(d(0))) = 0 Then Exit Function      'struct tm: second, minute, hour, day, month, year
  LocalTime = (DateSerial((d(5) + 1900), (d(4) + 1), d(3)) + TimeSerial(d(2), d(1), d(0)))
End Function

'--- Listing a folder ---

'Starts a list of the folder's entries (NextInFolder); NO_HANDLE when it can't be read.
Public Function OpenFolder(Path As String) As LongPtr
  OpenFolder = c_opendir(PathPtr(Path))
  If Done(OpenFolder <> 0) = False Then OpenFolder = NO_HANDLE
End Function

'The next entry, without "." and "..". False at the end (FileError = 0) or when the folder can't be read on.
Public Function NextInFolder(ByVal hFolder As LongPtr, Name As String, Info As FILE_INFO) As Boolean
  Dim e As LongPtr, s As FL_STAT, t As FL_STAT, kind As Byte, fd As Long
  m_Error = 0
  If (hFolder = 0) Or (hFolder = NO_HANDLE) Then Exit Function
  Do
    'The end and an error both give 0: only an error sets errno.
    Call c_memset(c_errno(), 0, 4)
    e = c_readdir(hFolder)
    If e = 0 Then
      m_Error = Err.LastDllError
      Exit Function
    End If
    Name = TextAt(e + DIRENT_NAME)
  Loop While (Name = ".") Or (Name = "..")
  Call c_memcpy(kind, (e + DIRENT_KIND), 1)
  fd = c_dirfd(hFolder)
  If c_statx(fd, (e + DIRENT_NAME), AT_SYMLINK_NOFOLLOW, STATX_USED, s) <> 0 Then
    'Gone already, or not allowed: the copy will tell why when it opens it.
    Info.Attributes = 0
    If kind = 4 Then Info.Attributes = FILE_ATTRIBUTE_DIRECTORY
    Info.Mode = 0
    Info.Size = 0
    Info.Created = 0
    Info.Accessed = 0
    Info.Written = 0
  ElseIf (s.Mode And KIND_MASK) = KIND_LINK Then
    If c_statx(fd, (e + DIRENT_NAME), 0, STATX_USED, t) = 0 Then
      InfoOf t, Info
    Else
      InfoOf s, Info
      Info.Size = 0
    End If
    Info.Attributes = (Info.Attributes Or FILE_ATTRIBUTE_REPARSE_POINT)
  Else
    InfoOf s, Info
  End If
  NextInFolder = True
End Function

Public Sub CloseFolder(ByVal hFolder As LongPtr)
  If (hFolder <> 0) And (hFolder <> NO_HANDLE) Then Call c_closedir(hFolder)
End Sub

'--- Making, renaming and deleting ---

'Makes one folder; True also when it is there already. Mode: the permissions of the folder it is a copy of (this user may
'always use it), so that nobody sees more of it than there; 0 = the usual ones.
Public Function MakeOneFolder(Path As String, Optional ByVal Mode As Long = 0) As Boolean
  Dim m As Long
  If Mode = 0 Then m = MODE_ALL Else m = ((Mode And MODE_ALL) Or MODE_OWNER)
  If Done(c_mkdir(PathPtr(Path), m) = 0) Then
    MakeOneFolder = True
  ElseIf m_Error = EEXIST Then
    MakeOneFolder = FolderExists(Path)
    m_Error = EEXIST
  End If
End Function

Public Function RemoveOneFolder(Path As String) As Boolean
  RemoveOneFolder = Done(c_rmdir(PathPtr(Path)) = 0)
End Function

Public Function RemoveFile(Path As String) As Boolean
  RemoveFile = Done(c_unlink(PathPtr(Path)) = 0)
End Function

'Renames a file, on the same file system only (ERR_NOT_SAME_DEVICE). Replace: over a file that is there. ToDisk: its data is
'on the disk before it gets the name, and the name when this returns.
Public Function RenameFile(FromPath As String, ToPath As String, ByVal Replace As Boolean, Optional ByVal ToDisk As Boolean = False) As Boolean
  Dim fd As Long, s As FL_STAT
  If ToDisk Then
    fd = c_open(PathPtr(FromPath), O_USUAL, 0)
    If Done(fd <> -1) = False Then Exit Function
    RenameFile = EndWriting(fd, True)
    Call c_close(fd)
    If RenameFile = False Then Exit Function
    RenameFile = False
  End If
  If Replace = False Then
    If Done(c_renameat2(AT_FDCWD, PathPtr(FromPath), AT_FDCWD, PathPtr(ToPath, True), RENAME_NOREPLACE) = 0) Then
      RenameFile = True
      Exit Function
    End If
    If (m_Error <> EINVAL) And (m_Error <> ENOSYS) Then Exit Function
    'A file system without that: looked at first.
    If c_statx(AT_FDCWD, PathPtr(ToPath), AT_SYMLINK_NOFOLLOW, STATX_USED, s) = 0 Then
      m_Error = EEXIST
      Exit Function
    End If
  End If
  RenameFile = Done(c_rename(PathPtr(FromPath), PathPtr(ToPath, True)) = 0)
  If RenameFile And ToDisk Then FolderToDisk FolderAbove(ToPath)
End Function

'--- Reading and writing ---

'Opens an ordinary file for reading. Raw: past the cache; where the file system refuses that, through it, and Raw becomes
'False (what the cache holds of the file is dropped first, so it is read from the disk).
Public Function OpenToRead(Path As String, Raw As Boolean) As LongPtr
  Dim fd As Long, asked As Boolean
  asked = Raw
  fd = OpenFile(Path, O_USUAL, 0, Raw)
  If (fd <> -1) And (Raw = False) Then
    If asked Then Call c_posix_fadvise(fd, 0, 0, FADV_DONTNEED)
    Call c_posix_fadvise(fd, 0, 0, FADV_SEQUENTIAL)
  End If
  OpenToRead = fd
End Function

'Creates a file for writing, emptying one that is there. Raw as in OpenToRead. Only the user can read it until it is done
'and gets its permissions (CopyAttributes).
Public Function OpenToWrite(Path As String, Raw As Boolean) As LongPtr
  OpenToWrite = OpenFile(Path, (O_USUAL Or O_WRONLY Or O_CREAT Or O_TRUNC Or O_NOFOLLOW), MODE_PRIVATE, Raw)
End Function

Private Function OpenFile(Path As String, ByVal Flags As Long, ByVal Mode As Long, Raw As Boolean) As Long
  Dim fd As Long, s As FL_STAT, none As Long
  fd = -1
  If Raw Then
    fd = OpenOnce(Path, (Flags Or O_DIRECT), Mode)
    If (fd = -1) And (m_Error = EINVAL) Then Raw = False
  End If
  If Raw = False Then fd = OpenOnce(Path, Flags, Mode)
  If fd <> -1 Then
    If Done(c_statx(fd, VarPtr(none), AT_EMPTY_PATH, STATX_USED, s) = 0) = False Then
      Call c_close(fd)
      fd = -1
    ElseIf (s.Mode And KIND_MASK) <> KIND_FILE Then
      Call c_close(fd)
      fd = -1
      m_Error = ERR_SPECIAL_FILE
    End If
  End If
  OpenFile = fd
End Function

Private Function OpenOnce(Path As String, ByVal Flags As Long, ByVal Mode As Long) As Long
  Do
    OpenOnce = c_open(PathPtr(Path), Flags, Mode)
    If Done(OpenOnce <> -1) Then Exit Do
  Loop While m_Error = EINTR
End Function

'Adds a line to the end of a text file (UTF-8), made when needed.
Public Function AppendLine(Path As String, Text As String) As Boolean
  Dim fd As Long, b() As Byte, n As Long
  fd = OpenOnce(Path, (O_USUAL Or O_WRONLY Or O_CREAT Or O_APPEND), MODE_NEWFILE)
  If fd = -1 Then Exit Function
  n = BytesOf((Text & vbLf), b)
  AppendLine = Done(c_write(fd, VarPtr(b(0)), n) = n)
  Call c_close(fd)
End Function

'Reads up to Length bytes at Offset (raw) into the memory at Address. Got < Length: the end of the file.
Public Function ReadAt(ByVal hFile As LongPtr, ByVal Offset As Currency, ByVal Address As LongPtr, ByVal Length As Long, Got As Long) As Boolean
  Dim r As LongPtr, p As LongLong, again As Boolean
  Got = 0
  p = BytesIn(Offset)
  Do While Got < Length
    r = c_pread(CLng(hFile), (Address + Got), (Length - Got), (p + Got))
    If r > 0 Then
      Got = (Got + CLng(r))
    ElseIf r = 0 Then
      Exit Do
    Else
      m_Error = Err.LastDllError
      'EINVAL: once more, through the cache: an odd place (after the last whole sector), or the file system can't do it.
      again = (m_Error = EINTR)
      If m_Error = EINVAL Then again = StopDirect(hFile)
      If again = False Then
        Got = 0
        Exit Function
      End If
    End If
  Loop
  ReadAt = True
End Function

'Writes Length bytes at Offset (raw). Through the cache: returns when they are on the disk.
Public Function WriteAt(ByVal hFile As LongPtr, ByVal Offset As Currency, ByVal Address As LongPtr, ByVal Length As Long) As Boolean
  Dim r As LongPtr, p As LongLong, n As Long, again As Boolean
  p = BytesIn(Offset)
  Do While n < Length
    r = c_pwrite(CLng(hFile), (Address + n), (Length - n), (p + n))
    If r > 0 Then
      n = (n + CLng(r))
    ElseIf r = 0 Then
      m_Error = ERR_DISK_FULL
      Exit Function
    Else
      m_Error = Err.LastDllError
      again = (m_Error = EINTR)
      If m_Error = EINVAL Then again = StopDirect(hFile)      'once more, through the cache
      If again = False Then Exit Function
    End If
  Loop
  WriteAt = True
  If (c_fcntl(CLng(hFile), F_GETFL, 0) And O_DIRECT) <> 0 Then Exit Function
  If c_sync_file_range(CLng(hFile), p, Length, SYNC_RANGE_ALL) <> 0 Then
    m_Error = Err.LastDllError
    'A file system that can't do this is no error: EndWriting asks for all of it.
    WriteAt = ((m_Error = EINVAL) Or (m_Error = ENOSYS) Or (m_Error = EOPNOTSUPP) Or (m_Error = EINTR))
  End If
End Function

'Lets a file opened past the cache go through it from now on. False if it already does.
Private Function StopDirect(ByVal hFile As LongPtr) As Boolean
  Dim f As Long
  f = c_fcntl(CLng(hFile), F_GETFL, 0)
  If (f = -1) Or ((f And O_DIRECT) = 0) Then Exit Function
  StopDirect = (c_fcntl(CLng(hFile), F_SETFL, (f And (Not O_DIRECT))) = 0)
End Function

'After the last write: what the system still holds back must have reached the disk, if its errors would be lost otherwise.
'(Always: nothing else would tell an error, so ToDisk makes no difference.)
Public Function EndWriting(ByVal hFile As LongPtr, ByVal ToDisk As Boolean) As Boolean
  Do
    If Done(c_fsync(CLng(hFile)) = 0) Then
      EndWriting = True
      Exit Function
    End If
  Loop While m_Error = EINTR
  EndWriting = (m_Error = EINVAL)      'the file system has nothing to do for it
End Function

'A folder's own entries to the disk: on FAT a new folder, or a part of a file's long name, is not there yet when the file is.
Public Sub FolderToDisk(Path As String)
  Dim fd As Long
  fd = OpenOnce(Path, O_USUAL, 0)
  If fd = -1 Then Exit Sub
  Call c_fsync(fd)
  Call c_close(fd)
End Sub

'Brings all that was written to the file system of Folder to its disk. False: some of it could not be written (the error comes
'once; which file it was is not known).
Public Function FlushTarget(Folder As String) As Boolean
  Dim fd As Long
  fd = OpenOnce(Folder, O_USUAL, 0)
  If fd = -1 Then
    FlushTarget = (m_Error = EACCES)      'a folder that can be written but not read
    Exit Function
  End If
  If Done(c_syncfs(fd) = 0) Then FlushTarget = True Else FlushTarget = ((m_Error = EINVAL) Or (m_Error = ENOSYS) Or (m_Error = EINTR))
  Call c_close(fd)
End Function

'Sets the end of a file that is being written.
Public Function SetFileEnd(ByVal hFile As LongPtr, Path As String, ByVal Size As Currency) As Boolean
  SetFileEnd = Done(c_ftruncate(CLng(hFile), BytesIn(Size)) = 0)
End Function

'False if a handle can't be used any more: its file is not the one at Path now (its drive was unplugged; plugged in again it
'is another one to Linux).
Public Function HandleWorks(ByVal hFile As LongPtr, Path As String) As Boolean
  Dim a As FL_STAT, b As FL_STAT, none As Long
  If hFile = NO_HANDLE Then Exit Function
  If c_statx(CLng(hFile), VarPtr(none), AT_EMPTY_PATH, STATX_USED, a) <> 0 Then Exit Function
  If c_statx(AT_FDCWD, PathPtr(Path), 0, STATX_USED, b) <> 0 Then Exit Function
  HandleWorks = ((a.Inode = b.Inode) And (a.DevMajor = b.DevMajor) And (a.DevMinor = b.DevMinor))
End Function

'Closes a file; NO_HANDLE is ignored. FileError keeps what it was.
Public Sub CloseFile(ByVal hFile As LongPtr)
  If hFile <> NO_HANDLE Then Call c_close(CLng(hFile))
End Sub

'--- The simple copy, for small files ---

'Through the cache; ToDisk: the copy is on the disk when it returns. Returns COPYRESULT_DONE, COPYRESULT_STOPPED (the client stopped it), or -1 if it failed (the own engine
'then tries the file, and asks its errors).
Public Function CopyWithSystem(FromPath As String, ToPath As String, Client As ICopyClient, ByVal ToDisk As Boolean) As Long
  Dim hs As Long, hd As Long, r As LongPtr, w As LongPtr, n As LongPtr, total As LongLong, ok As Boolean
  CopyWithSystem = -1
  hs = OpenFile(FromPath, O_USUAL, 0, False)
  If hs = -1 Then Exit Function
  hd = OpenFile(ToPath, (O_USUAL Or O_WRONLY Or O_CREAT Or O_TRUNC Or O_NOFOLLOW), MODE_PRIVATE, False)
  If hd = -1 Then
    Call c_close(hs)
    Exit Function
  End If
  ReDim Preserve m_Small(0 To (SMALL_BUFFER - 1))
  Do
    r = c_pread(hs, VarPtr(m_Small(0)), SMALL_BUFFER, total)
    ok = (r = 0)
    If r <= 0 Then Exit Do
    n = 0
    Do While n < r
      w = c_write(hd, (VarPtr(m_Small(0)) + n), (r - n))
      If w <= 0 Then Exit Do
      n = (n + w)
    Loop
    If n < r Then Exit Do
    total = (total + r)
    If Client.CopyProgress(RawOf(total)) = False Then
      CopyWithSystem = COPYRESULT_STOPPED
      Exit Do
    End If
  Loop
  Call c_close(hs)
  If ok And ToDisk Then ok = EndWriting(hd, True)
  If c_close(hd) <> 0 Then ok = False
  If ok Then CopyWithSystem = COPYRESULT_DONE Else Call RemoveFile(ToPath)
End Function

'--- Reading past the cache, memory, checksums ---

'Every file system may be asked; one that can't refuses it (OpenToRead, ReadAt).
Public Function CanUnbuffer(Path As String) As Boolean
  CanUnbuffer = True
End Function

'Page-aligned memory for the copy's blocks, or 0.
Public Function AllocBlock(ByVal Size As Long) As LongPtr
  AllocBlock = c_mmap(0, Size, 3, &H22, -1, 0)      'read and write; private, no file
  If AllocBlock = -1 Then AllocBlock = 0
End Function

Public Sub FreeBlock(ByVal Address As LongPtr, ByVal Size As Long)
  If Address <> 0 Then Call c_munmap(Address, Size)
End Sub

'True: SystemCrc works here (zlib is installed).
Public Function HasSystemCrc() As Boolean
  Dim b As Byte, r As LongLong
  If m_CrcState = 0 Then
    m_CrcState = 2
    On Error Resume Next
    r = z_crc32(0, VarPtr(b), 1)
    If (Err.Number = 0) And (r = 3523407757^) Then m_CrcState = 1     'the CRC-32 of one zero byte
    On Error GoTo 0
  End If
  HasSystemCrc = (m_CrcState = 1)
End Function

'CRC-32 (the one of ZIP) of Length bytes at Address, going on from Crc.
Public Function SystemCrc(ByVal Crc As Long, ByVal Address As LongPtr, ByVal Length As Long) As Long
  Dim v As FL_64, l As FL_LONGS
  If Length <= 0 Then
    SystemCrc = Crc
    Exit Function
  End If
  l.Low = Crc
  LSet v = l
  v.Value = z_crc32(v.Value, Address, Length)
  LSet l = v
  SystemCrc = l.Low
End Function

Public Sub CopyFromMemory(Buffer() As Byte, ByVal Address As LongPtr, ByVal Length As Long)
  Call c_memcpy(Buffer(0), Address, Length)
End Sub

'Milliseconds, from any start (it wraps around).
Public Function TickCount() As Long
  Dim t(0 To 1) As LongLong, l As FL_LONGS, v As FL_64
  Call c_clock_gettime(1, VarPtr(t(0)))
  v.Value = ((t(0) * 1000) + (t(1) \ 1000000))
  LSet l = v
  TickCount = l.Low
End Function

'--- Private helpers ---

Private Sub InfoOf(s As FL_STAT, Info As FILE_INFO)
  Dim k As Long
  k = (s.Mode And KIND_MASK)
  Info.Mode = (s.Mode And &HFFF&)
  Info.Attributes = 0
  If k = KIND_FOLDER Then
    Info.Attributes = FILE_ATTRIBUTE_DIRECTORY
    Info.Size = 0
  Else
    Info.Size = RawOf(s.Size)
  End If
  If (Info.Mode And MODE_WRITE) = 0 Then Info.Attributes = (Info.Attributes Or FILE_ATTRIBUTE_READONLY)
  Info.Created = TimeOf(s.BSec, s.BNsec)
  Info.Accessed = TimeOf(s.ASec, s.ANsec)
  Info.Written = TimeOf(s.MSec, s.MNsec)
End Sub

Private Function TimeOf(ByVal Seconds As LongLong, ByVal Nanoseconds As Long) As LongLong
  TimeOf = (((Seconds + SECONDS_1601) * TICKS_SECOND) + (Nanoseconds \ 100))
End Function

Private Function RawOf(ByVal Bytes As LongLong) As Currency
  Dim v As FL_64, c As FL_CUR
  v.Value = Bytes
  LSet c = v
  RawOf = c.Value
End Function

Private Function BytesIn(ByVal Raw As Currency) As LongLong
  Dim v As FL_64, c As FL_CUR
  c.Value = Raw
  LSet v = c
  BytesIn = v.Value
End Function
