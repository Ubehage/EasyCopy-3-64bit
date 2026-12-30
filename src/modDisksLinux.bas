Attribute VB_Name = "modDisksLinux"
Option Explicit

'Which disks a job uses, for the queue (D9), on Linux; modDisks.bas (Windows) has the same public procedures and the rules.
'A job's disks are a mask, so "shares a disk" is an And:
'  bits 0 to 22   disks (/sys/block), numbered as the launcher meets them: only the launcher compares masks. LVM, RAID,
'                 encryption and image files count as the disks below them. A file system without a disk (memory, FUSE) has
'                 a number of its own.
'  bit 23         every one from the 24th
'  bits 24 to 30  network folders, by server (as on Windows)
'What can't be found out counts as every disk (DISKS_ALL).

Public Const DISKS_ALL As Long = &H7FFFFFFF

Private Declare Function c_realpath Lib "libc.so.6" Alias "realpath" (ByVal Path As LongPtr, ByVal Buffer As LongPtr) As LongPtr
Private Declare Sub c_free Lib "libc.so.6" Alias "free" (ByVal Address As LongPtr)

Dim m_Keys() As String      'the disks met so far, 0 to m_KeyCount - 1
Dim m_KeyCount As Long

'The disks of the job in modJob (every source and every target).
Public Function JobDiskMask() As Long
  Dim i As Long, m As Long
  For i = 1 To JobSourceCount
    m = (m Or PathDiskMask(JobSources(i).Path))
    If Len(Trim$(JobSources(i).Target)) > 0 Then m = (m Or PathDiskMask(JobSources(i).Target))
  Next
  JobDiskMask = m
End Function

'The disks of one path (it need not exist yet).
Public Function PathDiskMask(ByVal Path As String) As Long
  PathDiskMask = MaskOf(Path, 0)
End Function

Private Function MaskOf(Path As String, ByVal Depth As Long) As Long
  Dim p As String, r As String, lines() As String, f() As String, i As Long, k As Long, mp As String, best As Long, found As Long, src As String, fs As String
  If Len(Path) = 0 Then Exit Function
  MaskOf = DISKS_ALL
  If (Left$(Path, 1) <> "/") Or (Depth > 8) Then Exit Function
  'The path without links, or that of the nearest folder above it that exists.
  p = Path
  Do
    r = RealPath(p)
    If Len(r) > 0 Then Exit Do
    p = FolderAbove(p)
    If Len(p) = 0 Then p = "/"
  Loop
  'The mount it is on: the longest mount point it begins with; of two equal ones the later covers the other.
  lines = Split(ReadSystemFile("/proc/self/mountinfo"), vbLf)
  best = -1
  found = -1
  For i = 0 To UBound(lines)
    f = Split(lines(i), " ")
    If UBound(f) >= 6 Then
      mp = Unescape(f(4))
      If (mp = "/") Or (r = mp) Or (Left$(r, (Len(mp) + 1)) = (mp & "/")) Then
        If Len(mp) >= best Then
          best = Len(mp)
          found = i
        End If
      End If
    End If
  Next
  If found = -1 Then Exit Function
  k = InStr(lines(found), " - ")
  If k = 0 Then Exit Function
  f = Split(Mid$(lines(found), (k + 3)), " ")
  If UBound(f) < 1 Then Exit Function
  fs = f(0)
  src = Unescape(f(1))
  f = Split(lines(found), " ")
  p = RealPath("/sys/dev/block/" & f(2))
  If (Len(p) = 0) And (Left$(src, 5) = "/dev/") Then
    'btrfs gives a number of its own: its device's name helps.
    r = RealPath(src)
    p = RealPath("/sys/class/block/" & Replace$(Mid$(r, 6), "/", "!"))
  End If
  If Len(p) > 0 Then
    MaskOf = DeviceMask(p, Depth)
    If fs = "btrfs" Then MaskOf = (MaskOf Or PoolMask(ItemName(p), Depth))
  ElseIf Left$(src, 2) = "//" Then
    MaskOf = ServerMask(Mid$(src, 3))
  ElseIf InStr(src, ":/") > 1 Then
    MaskOf = ServerMask(Left$(src, (InStr(src, ":/") - 1)))
  ElseIf fs = "zfs" Then
    MaskOf = KeyMask("zfs " & Split((src & "/"), "/")(0))
  Else
    MaskOf = KeyMask("mount " & f(2))
  End If
End Function

'The disks of a block device, given as its folder in /sys/devices.
Private Function DeviceMask(ByVal Device As String, ByVal Depth As Long) As Long
  Dim h As LongPtr, n As String, i As FILE_INFO, m As Long, s As String
  If Depth > 8 Then
    DeviceMask = DISKS_ALL
    Exit Function
  End If
  If GetAttributes(Device & "/partition") <> NO_ATTRIBUTES Then Device = FolderAbove(Device)
  s = ReadSystemFile(Device & "/loop/backing_file")
  If Len(s) > 0 Then
    'An image file: the disk that the file is on.
    DeviceMask = MaskOf(Replace$(s, vbLf, ""), (Depth + 1))
    Exit Function
  End If
  h = OpenFolder(Device & "/slaves")
  If h <> NO_HANDLE Then
    Do While NextInFolder(h, n, i)
      m = (m Or DeviceMask(RealPath(Device & "/slaves/" & n), (Depth + 1)))
    Loop
    CloseFolder h
  End If
  If m = 0 Then m = KeyMask("disk " & ItemName(Device))
  DeviceMask = m
End Function

'btrfs may use several devices: all those of the pool that Device is in.
Private Function PoolMask(Device As String, ByVal Depth As Long) As Long
  Const POOLS As String = "/sys/fs/btrfs"
  Dim h As LongPtr, hd As LongPtr, pool As String, n As String, i As FILE_INFO, d As String
  h = OpenFolder(POOLS)
  If h = NO_HANDLE Then Exit Function
  Do While NextInFolder(h, pool, i)
    d = (POOLS & "/" & pool & "/devices")
    If GetAttributes(d & "/" & Device) <> NO_ATTRIBUTES Then
      hd = OpenFolder(d)
      Do While NextInFolder(hd, n, i)
        PoolMask = (PoolMask Or DeviceMask(RealPath(d & "/" & n), (Depth + 1)))
      Loop
      CloseFolder hd
    End If
  Loop
  CloseFolder h
End Function

'The bit of a disk or a file system without one.
Private Function KeyMask(Key As String) As Long
  Dim i As Long
  For i = 0 To (m_KeyCount - 1)
    If m_Keys(i) = Key Then Exit For
  Next
  If i = m_KeyCount Then
    ReDim Preserve m_Keys(0 To m_KeyCount)
    m_Keys(m_KeyCount) = Key
    m_KeyCount = (m_KeyCount + 1)
  End If
  If i > 23 Then i = 23
  KeyMask = (2 ^ i)
End Function

'A server's bit: "server/share/..." or "user@server".
Private Function ServerMask(ByVal Rest As String) As Long
  Dim p As Long, i As Long, h As Long
  p = InStr(Rest, "/")
  If p > 0 Then Rest = Left$(Rest, (p - 1))
  Rest = LCase$(Mid$(Rest, (InStrRev(Rest, "@") + 1)))
  If Len(Rest) = 0 Then
    ServerMask = DISKS_ALL
    Exit Function
  End If
  For i = 1 To Len(Rest)
    h = (((h * 31) + (AscW(Mid$(Rest, i, 1)) And &HFFFF&)) And &HFFFF&)
  Next
  ServerMask = (2 ^ (24 + (h Mod 7)))
End Function

'Path without links and "..", or "" when it does not exist.
Private Function RealPath(Path As String) As String
  Dim b() As Byte, a As LongPtr
  If Len(Path) = 0 Then Exit Function
  Call BytesOf(Path, b)
  a = c_realpath(VarPtr(b(0)), 0)
  If a = 0 Then Exit Function
  RealPath = TextAt(a)
  c_free a
End Function

'mountinfo writes a space, a tab, a line end and "\" as "\" and three octal digits.
Private Function Unescape(Text As String) As String
  Unescape = Replace$(Replace$(Replace$(Replace$(Text, "\040", " "), "\011", vbTab), "\012", vbLf), "\134", "\")
End Function
