Attribute VB_Name = "modProcessLinux"
Option Explicit

'Processes, pipes, shared memory and Unicode files on Linux; the same public procedures as modProcess.bas (Windows).
'
'  - The launcher and the workers run as the user: there is no question for more rights. To copy what only the
'    administrator may read, the program itself is started with sudo.
'  - Every process is started in a session of its own (it outlives the terminal and the window that started it), with
'    nothing on its standard input and output.
'  - A process handle is a "pidfd". A process that has ended is reaped when somebody asks for it.
'  - The pipe is a Unix socket with a name that is no file ("abstract"), so nothing stays behind. Both ends ask the system
'    which process is at the other end.
'  - The shared memory is a file in the user's own folder for running programs. Everybody who uses it holds a lock on it;
'    a main window that finds no lock empties it, so nothing old is ever read.

Global Const ERROR_CANCELLED As Long = 125      'ECANCELED; never given here
Global Const PIPE_PREFIX As String = ""         'before the pipe's name

Private Const EINTR As Long = 4
Private Const EAGAIN As Long = 11
Private Const EPERM As Long = 1
Private Const O_CREAT As Long = &H40
Private Const O_USUAL As Long = &HA0002         'O_RDWR, O_CLOEXEC, O_NOFOLLOW
Private Const O_READ As Long = &H80000          'O_RDONLY, O_CLOEXEC
Private Const O_CLOEXEC As Long = &H80000
Private Const LOCK_SH As Long = 1
Private Const LOCK_EX As Long = 2
Private Const LOCK_NB As Long = 4
Private Const SYS_PIDFD_OPEN As Long = 434
Private Const POLLIN As Integer = 1
Private Const WNOHANG As Long = 1
Private Const WEXITED As Long = 4
Private Const P_PIDFD As Long = 3
Private Const SPAWN_SETSID As Long = &H80
Private Const SOCK_KIND As Long = &H80801       'SOCK_STREAM, SOCK_NONBLOCK, SOCK_CLOEXEC
Private Const SOL_SOCKET As Long = 1
Private Const SO_PEERCRED As Long = 17
Private Const FIONREAD As Long = &H541B
Private Const MSG_PEEK As Long = 2
Private Const MSG_DONTWAIT As Long = &H40
Private Const MSG_NOSIGNAL As Long = &H4000
Private Const MODE_PRIVATE As Long = &H180      'rw-------
Private Const MODE_PRIVATE_FOLDER As Long = &H1C0
Private Const RUN_FOLDER As String = "UbeEasyCopy64-"

Private Const MAX_JOBFILE_BYTES As Long = 16777216   'a job order is never near this size

Private Type PL_POLL
  Fd As Long
  Events As Integer
  Found As Integer
End Type

Private Type PL_PEER
  ProcessID As Long
  Uid As Long
  Gid As Long
End Type

Private Declare Function c_open Lib "libc.so.6" Alias "open" (ByVal Path As LongPtr, ByVal Flags As Long, ByVal Mode As Long) As Long
Private Declare Function c_close Lib "libc.so.6" Alias "close" (ByVal Fd As Long) As Long
Private Declare Function c_read Lib "libc.so.6" Alias "read" (ByVal Fd As Long, ByVal Buffer As LongPtr, ByVal Count As LongPtr) As LongPtr
Private Declare Function c_lseek Lib "libc.so.6" Alias "lseek" (ByVal Fd As Long, ByVal Offset As LongLong, ByVal Whence As Long) As LongLong
Private Declare Function c_ftruncate Lib "libc.so.6" Alias "ftruncate" (ByVal Fd As Long, ByVal Length As LongLong) As Long
Private Declare Function c_flock Lib "libc.so.6" Alias "flock" (ByVal Fd As Long, ByVal Operation As Long) As Long
Private Declare Function c_mmap Lib "libc.so.6" Alias "mmap" (ByVal Address As LongPtr, ByVal Length As LongPtr, ByVal Prot As Long, ByVal Flags As Long, ByVal Fd As Long, ByVal Offset As LongLong) As LongPtr
Private Declare Function c_munmap Lib "libc.so.6" Alias "munmap" (ByVal Address As LongPtr, ByVal Length As LongPtr) As Long
Private Declare Function c_mkdir Lib "libc.so.6" Alias "mkdir" (ByVal Path As LongPtr, ByVal Mode As Long) As Long
Private Declare Function c_statx Lib "libc.so.6" Alias "statx" (ByVal DirFd As Long, ByVal Path As LongPtr, ByVal Flags As Long, ByVal Mask As Long, ByVal Buffer As LongPtr) As Long
Private Declare Function c_geteuid Lib "libc.so.6" Alias "geteuid" () As Long
Private Declare Function c_readlink Lib "libc.so.6" Alias "readlink" (ByVal Path As LongPtr, ByVal Buffer As LongPtr, ByVal Size As LongPtr) As LongPtr
Private Declare Function c_kill Lib "libc.so.6" Alias "kill" (ByVal ProcessID As Long, ByVal Signal As Long) As Long
Private Declare Function c_syscall Lib "libc.so.6" Alias "syscall" (ByVal Number As LongPtr, ByVal A As LongPtr, ByVal B As LongPtr) As LongPtr
Private Declare Function c_poll Lib "libc.so.6" Alias "poll" (List As PL_POLL, ByVal Count As LongPtr, ByVal Timeout As Long) As Long
Private Declare Function c_waitpid Lib "libc.so.6" Alias "waitpid" (ByVal ProcessID As Long, Status As Long, ByVal Options As Long) As Long
Private Declare Function c_waitid Lib "libc.so.6" Alias "waitid" (ByVal Kind As Long, ByVal Id As Long, ByVal Info As LongPtr, ByVal Options As Long) As Long
Private Declare Function c_dlsym Lib "libc.so.6" Alias "dlsym" (ByVal Library As LongPtr, ByVal Name As String) As LongPtr
Private Declare Function c_posix_spawnp Lib "libc.so.6" Alias "posix_spawnp" (ProcessID As Long, ByVal File As LongPtr, ByVal Actions As LongPtr, ByVal Attributes As LongPtr, ByVal Args As LongPtr, ByVal Environment As LongPtr) As Long
Private Declare Function c_attr_init Lib "libc.so.6" Alias "posix_spawnattr_init" (ByVal Attributes As LongPtr) As Long
Private Declare Function c_attr_setflags Lib "libc.so.6" Alias "posix_spawnattr_setflags" (ByVal Attributes As LongPtr, ByVal Flags As Long) As Long
Private Declare Function c_attr_destroy Lib "libc.so.6" Alias "posix_spawnattr_destroy" (ByVal Attributes As LongPtr) As Long
Private Declare Function c_actions_init Lib "libc.so.6" Alias "posix_spawn_file_actions_init" (ByVal Actions As LongPtr) As Long
Private Declare Function c_actions_addopen Lib "libc.so.6" Alias "posix_spawn_file_actions_addopen" (ByVal Actions As LongPtr, ByVal Fd As Long, ByVal Path As String, ByVal Flags As Long, ByVal Mode As Long) As Long
Private Declare Function c_actions_destroy Lib "libc.so.6" Alias "posix_spawn_file_actions_destroy" (ByVal Actions As LongPtr) As Long

Private Declare Function c_socket Lib "libc.so.6" Alias "socket" (ByVal Family As Long, ByVal Kind As Long, ByVal Protocol As Long) As Long
Private Declare Function c_bind Lib "libc.so.6" Alias "bind" (ByVal Fd As Long, ByVal Address As LongPtr, ByVal Length As Long) As Long
Private Declare Function c_listen Lib "libc.so.6" Alias "listen" (ByVal Fd As Long, ByVal Backlog As Long) As Long
Private Declare Function c_accept4 Lib "libc.so.6" Alias "accept4" (ByVal Fd As Long, ByVal Address As LongPtr, ByVal Length As LongPtr, ByVal Flags As Long) As Long
Private Declare Function c_connect Lib "libc.so.6" Alias "connect" (ByVal Fd As Long, ByVal Address As LongPtr, ByVal Length As Long) As Long
Private Declare Function c_dup3 Lib "libc.so.6" Alias "dup3" (ByVal Fd As Long, ByVal NewFd As Long, ByVal Flags As Long) As Long
Private Declare Function c_getsockopt Lib "libc.so.6" Alias "getsockopt" (ByVal Fd As Long, ByVal Level As Long, ByVal Name As Long, Value As PL_PEER, Length As Long) As Long
Private Declare Function c_ioctl Lib "libc.so.6" Alias "ioctl" (ByVal Fd As Long, ByVal Request As LongPtr, Value As Long) As Long
Private Declare Function c_send Lib "libc.so.6" Alias "send" (ByVal Fd As Long, ByVal Buffer As LongPtr, ByVal Count As LongPtr, ByVal Flags As Long) As LongPtr
Private Declare Function c_recv Lib "libc.so.6" Alias "recv" (ByVal Fd As Long, ByVal Buffer As LongPtr, ByVal Count As LongPtr, ByVal Flags As Long) As LongPtr

Dim m_RunFolder As String        'GetTempFolder
Dim m_BlockFd As Long            'the shared memory's file, 0 = none
Dim m_BlockSize As Long

'--- Command line and system ---

'The command line as the system gives it. Item 0 is the program.
Public Function GetArguments() As String()
  Dim b() As Byte, n As Long, i As Long, k As Long, s() As String
  n = ReadBytes("/proc/self/cmdline", b)
  ReDim s(0 To 0)
  Do While i < n
    ReDim Preserve s(0 To k)
    s(k) = TextAt(VarPtr(b(i)))
    k = (k + 1)
    Do While b(i) <> 0
      i = (i + 1)
    Loop
    i = (i + 1)
  Loop
  GetArguments = s
End Function

'In quotes, for StartProcess (SplitArguments takes them away again).
Public Function QuoteArgument(Text As String) As String
  QuoteArgument = (Chr$(34) & Replace$(Replace$(Text, "\", "\\"), Chr$(34), ("\" & Chr$(34))) & Chr$(34))
End Function

'Parameters as separate texts: divided by spaces, except in quotes; "\" in quotes takes the next character as it is.
Private Function SplitArguments(Parameters As String, List() As String) As Long
  Dim i As Long, c As String, t As String, inside As Boolean, has As Boolean, n As Long
  ReDim List(0 To 0)
  For i = 1 To (Len(Parameters) + 1)
    c = Mid$(Parameters, i, 1)
    If (Len(c) = 0) Or ((c = " ") And (inside = False)) Then
      If has Then
        ReDim Preserve List(0 To n)
        List(n) = t
        n = (n + 1)
      End If
      t = ""
      has = False
    ElseIf c = Chr$(34) Then
      inside = Not inside
      has = True
    Else
      If inside And (c = "\") Then
        i = (i + 1)
        c = Mid$(Parameters, i, 1)
      End If
      t = (t & c)
      has = True
    End If
  Next
  SplitArguments = n
End Function

Public Function GetExePath() As String
  Dim b() As Byte, p() As Byte, n As LongPtr
  ReDim b(0 To 4096)
  Call BytesOf("/proc/self/exe", p)
  n = c_readlink(VarPtr(p(0)), VarPtr(b(0)), 4096)
  If n < 1 Then Exit Function
  b(CLng(n)) = 0
  GetExePath = TextAt(VarPtr(b(0)))
End Function

'A folder for this program's files while it runs, that only this user can open; ends with "/". "" if there is none.
Public Function GetTempFolder() As String
  Dim s As String
  If Len(m_RunFolder) = 0 Then
    s = Environ$("XDG_RUNTIME_DIR")
    If IsOwnFolder(s) = False Then
      s = Environ$("TMPDIR")
      If Left$(s, 1) <> "/" Then s = "/tmp"
      s = JoinPath(s, (RUN_FOLDER & c_geteuid()))
      MakePrivateFolder s
      If IsOwnFolder(s) = False Then Exit Function
    End If
    m_RunFolder = JoinPath(s, "")
  End If
  GetTempFolder = m_RunFolder
End Function

Private Sub MakePrivateFolder(Path As String)
  Dim p() As Byte
  Call BytesOf(Path, p)
  Call c_mkdir(VarPtr(p(0)), MODE_PRIVATE_FOLDER)
End Sub

'A real folder (no link) that belongs to this user, and nobody else may use.
Private Function IsOwnFolder(Path As String) As Boolean
  Dim p() As Byte, s(0 To 255) As Byte, uid As Long, m As Integer
  If Left$(Path, 1) <> "/" Then Exit Function
  Call BytesOf(Path, p)
  If c_statx(-100, VarPtr(p(0)), &H100, &H7FF, VarPtr(s(0))) <> 0 Then Exit Function
  CopyMemory uid, s(20), 4
  CopyMemory m, s(28), 2
  IsOwnFolder = ((uid = c_geteuid()) And ((m And &HF000&) = &H4000&) And ((m And &H3F) = 0))
End Function

'A whole small file (also of /proc and /sys, which tell no size) with a zero byte after it; returns its length.
Private Function ReadBytes(Path As String, Bytes() As Byte) As Long
  Dim fd As Long, p() As Byte, n As Long, r As LongPtr
  ReDim Bytes(0 To 8191)
  Call BytesOf(Path, p)
  fd = c_open(VarPtr(p(0)), O_READ, 0)
  If fd = -1 Then Exit Function
  Do
    If (UBound(Bytes) - n) < 4096 Then ReDim Preserve Bytes(0 To ((UBound(Bytes) * 2) + 1))
    r = c_read(fd, VarPtr(Bytes(n)), (UBound(Bytes) - n))
    If r > 0 Then n = (n + CLng(r))
  Loop While (r > 0) And (n < MAX_JOBFILE_BYTES)
  Call c_close(fd)
  Bytes(n) = 0
  ReadBytes = n
End Function

'The same as text; "" when it can't be read. (Also for modDisksLinux.)
Public Function ReadSystemFile(Path As String) As String
  Dim b() As Byte
  If ReadBytes(Path, b) > 0 Then ReadSystemFile = TextAt(VarPtr(b(0)))
End Function

'--- Processes ---

Public Function IsProcessRunning(ByVal ProcessID As Long) As Boolean
  Dim s As String, k As Long
  If ProcessID <= 0 Then Exit Function
  s = ReadSystemFile("/proc/" & ProcessID & "/stat")
  k = InStrRev(s, ")")
  If k = 0 Then
    'Another user's process may be hidden there.
    If c_kill(ProcessID, 0) = 0 Then IsProcessRunning = True Else IsProcessRunning = (Err.LastDllError = EPERM)
    Exit Function
  End If
  Select Case Mid$(s, (k + 2), 1)
    Case "Z", "X"      'ended, but the one who started it has not asked yet
      Call c_waitpid(ProcessID, k, WNOHANG)
    Case Else
      IsProcessRunning = True
  End Select
End Function

'A handle to watch a process with (HasProcessEnded), or 0. Close it with CloseHandle.
Public Function OpenProcessToWatch(ByVal ProcessID As Long) As LongPtr
  Dim h As LongPtr
  If ProcessID <= 0 Then Exit Function
  h = c_syscall(SYS_PIDFD_OPEN, ProcessID, 0)
  If h > 0 Then OpenProcessToWatch = h
End Function

Public Function HasProcessEnded(ByVal hProcess As LongPtr) As Boolean
  Dim p As PL_POLL, info(0 To 127) As Byte
  If hProcess = 0 Then Exit Function
  p.Fd = CLng(hProcess)
  p.Events = POLLIN
  If c_poll(p, 1, 0) <= 0 Then Exit Function
  HasProcessEnded = True
  Call c_waitid(P_PIDFD, CLng(hProcess), VarPtr(info(0)), (WEXITED Or WNOHANG))
End Function

Public Function GetProcessIdOf(ByVal hProcess As LongPtr) As Long
  Dim s As String, k As Long
  If hProcess = 0 Then Exit Function
  s = ReadSystemFile("/proc/self/fdinfo/" & hProcess)
  k = InStr(s, (vbLf & "Pid:"))
  If k > 0 Then GetProcessIdOf = CLng(Val(Trim$(Replace$(Mid$(s, (k + 5), 16), vbTab, " "))))
End Function

'Main window: starts this program with Parameters. Returns the process handle, or 0 and LastError.
Public Function StartElevated(Parameters As String, ByVal hWndOwner As LongPtr, LastError As Long) As LongPtr
  Dim pid As Long
  StartElevated = StartOwn(Parameters, pid, LastError)
End Function

'Starts this program with Parameters. Returns the process handle and ProcessID, or 0.
Public Function StartProcess(Parameters As String, ProcessID As Long) As LongPtr
  Dim e As Long
  StartProcess = StartOwn(Parameters, ProcessID, e)
End Function

Private Function StartOwn(Parameters As String, ProcessID As Long, LastError As Long) As LongPtr
  Dim a() As String, b() As String, n As Long, i As Long
  n = SplitArguments(Parameters, a)
  ReDim b(0 To n)
  b(0) = GetExePath()
  For i = 1 To n
    b(i) = a(i - 1)
  Next
  LastError = Spawn(b, ProcessID)
  If LastError <> 0 Then Exit Function
  StartOwn = OpenProcessToWatch(ProcessID)
  If StartOwn = 0 Then LastError = Err.LastDllError
End Function

'Runs a program (looked up in PATH) and waits until it ends. Returns 0 and ExitCode, or the system's error number when it
'could not be started.
Public Function RunProgram(Args() As String, ExitCode As Long) As Long
  Dim pid As Long, st As Long, r As Long
  RunProgram = Spawn(Args, pid)
  If RunProgram <> 0 Then Exit Function
  Do
    r = c_waitpid(pid, st, 0)
  Loop While (r = -1) And (Err.LastDllError = EINTR)
  If (st And &H7F) = 0 Then ExitCode = ((st \ &H100) And &HFF) Else ExitCode = (128 + (st And &H7F))
End Function

'Starts Args(0) with the other Args; returns 0 or the system's error number.
Private Function Spawn(Args() As String, ProcessID As Long) As Long
  Dim blob() As Byte, one() As Byte, at() As Long, p() As LongPtr, i As Long, n As Long, k As Long, total As Long
  Dim attr(0 To 511) As Byte, act(0 To 255) As Byte, env As LongPtr
  k = UBound(Args)
  ReDim at(0 To k)
  ReDim p(0 To (k + 1))
  For i = 0 To k
    n = (BytesOf(Args(i), one) + 1)
    ReDim Preserve blob(0 To ((total + n) - 1))
    CopyMemory blob(total), one(0), n
    at(i) = total
    total = (total + n)
  Next
  For i = 0 To k
    p(i) = (VarPtr(blob(0)) + at(i))
  Next
  env = c_dlsym(0, "environ")
  If env <> 0 Then CopyMemory env, ByVal env, LenB(env)
  Call c_attr_init(VarPtr(attr(0)))
  Call c_attr_setflags(VarPtr(attr(0)), SPAWN_SETSID)
  Call c_actions_init(VarPtr(act(0)))
  For i = 0 To 2
    Call c_actions_addopen(VarPtr(act(0)), i, "/dev/null", 2, 0)
  Next
  Spawn = c_posix_spawnp(ProcessID, p(0), VarPtr(act(0)), VarPtr(attr(0)), VarPtr(p(0)), env)
  Call c_actions_destroy(VarPtr(act(0)))
  Call c_attr_destroy(VarPtr(attr(0)))
End Function

'--- The pipe from a main window to the launcher ---

'The socket address of a pipe's name (struct sockaddr_un with a zero before the name); returns its length.
Private Function AddressOfPipe(PipeName As String, Address() As Byte) As Long
  Dim b() As Byte, n As Long
  n = BytesOf(PipeName, b)
  If (n < 1) Or (n > 107) Then Exit Function
  ReDim Address(0 To 109)
  Address(0) = 1                 'AF_UNIX
  CopyMemory Address(3), b(0), n
  AddressOfPipe = (n + 3)
End Function

'Main window: makes the pipe. Fails if one of that name exists already. Returns the handle, or 0.
Public Function CreatePipeServer(PipeName As String) As LongPtr
  Dim a() As Byte, n As Long, fd As Long
  n = AddressOfPipe(PipeName, a)
  If n = 0 Then Exit Function
  fd = c_socket(1, SOCK_KIND, 0)
  If fd = -1 Then Exit Function
  If c_bind(fd, VarPtr(a(0)), n) = 0 Then
    If c_listen(fd, 1) = 0 Then
      CreatePipeServer = fd
      Exit Function
    End If
  End If
  Call c_close(fd)
End Function

Private Function PeerOf(ByVal Fd As Long) As Long
  Dim p As PL_PEER, n As Long
  n = LenB(p)
  If c_getsockopt(Fd, SOL_SOCKET, SO_PEERCRED, p, n) = 0 Then PeerOf = p.ProcessID
End Function

'Main window: True once ExpectedProcessID has opened the pipe; hPipe is then the connection, and writes wait until the
'other end has room. Another process that opens it is thrown out.
Public Function PipeConnected(ByVal hPipe As LongPtr, ByVal ExpectedProcessID As Long) As Boolean
  Dim fd As Long
  If hPipe = 0 Then Exit Function
  fd = c_accept4(CLng(hPipe), 0, 0, O_CLOEXEC)
  If fd = -1 Then Exit Function
  If PeerOf(fd) = ExpectedProcessID Then PipeConnected = (c_dup3(fd, CLng(hPipe), O_CLOEXEC) <> -1)
  Call c_close(fd)
End Function

'Main window: sends one line. False when the pipe is broken (the launcher has ended).
Public Function WritePipeLine(ByVal hPipe As LongPtr, Line As String) As Boolean
  Dim s As String, n As LongPtr, r As LongPtr, total As LongPtr
  If hPipe = 0 Then Exit Function
  s = (Line & vbLf)
  total = LenB(s)
  Do While n < total
    r = c_send(CLng(hPipe), (StrPtr(s) + n), (total - n), MSG_NOSIGNAL)
    If r > 0 Then
      n = (n + r)
    ElseIf Err.LastDllError <> EINTR Then
      Exit Function
    End If
  Loop
  WritePipeLine = True
End Function

'Launcher: opens a main window's pipe, if that main window (ExpectedProcessID) made it. Returns the handle, or 0.
Public Function OpenPipeClient(PipeName As String, ByVal ExpectedProcessID As Long) As LongPtr
  Dim a() As Byte, n As Long, fd As Long
  n = AddressOfPipe(PipeName, a)
  If n = 0 Then Exit Function
  fd = c_socket(1, SOCK_KIND, 0)
  If fd = -1 Then Exit Function
  If c_connect(fd, VarPtr(a(0)), n) = 0 Then
    If PeerOf(fd) = ExpectedProcessID Then
      OpenPipeClient = fd
      Exit Function
    End If
  End If
  Call c_close(fd)
End Function

'Launcher: adds the complete lines that have arrived to Lines (Buffer keeps a line not yet complete), without waiting.
'False when the pipe is broken (the main window has ended or closed it) and all of it has been read.
Public Function ReadPipeLines(ByVal hPipe As LongPtr, Buffer As String, Lines As Collection) As Boolean
  Dim n As Long, r As LongPtr, s As String, p As Long, b As Byte, e As Long
  If c_ioctl(CLng(hPipe), FIONREAD, n) <> 0 Then Exit Function
  n = (n And (Not 1))
  If n = 0 Then
    r = c_recv(CLng(hPipe), VarPtr(b), 1, (MSG_PEEK Or MSG_DONTWAIT))
    If r = 0 Then Exit Function
    If r < 0 Then
      e = Err.LastDllError
      If (e <> EAGAIN) And (e <> EINTR) Then Exit Function
    End If
  Else
    s = String$((n \ 2), vbNullChar)
    r = c_recv(CLng(hPipe), StrPtr(s), n, MSG_DONTWAIT)      'all of it is there: r = n
    If r <> n Then Exit Function
    Buffer = (Buffer & s)
  End If
  p = InStr(Buffer, vbLf)
  Do While p > 0
    Lines.Add Left$(Buffer, (p - 1))
    Buffer = Mid$(Buffer, (p + 1))
    p = InStr(Buffer, vbLf)
  Loop
  ReadPipeLines = True
End Function

'--- Shared memory ---

'Opens the shared memory Name of Size bytes; Create: makes it when there is none (then it is all zeros). Returns its
'address, or 0 (also when it is smaller: made by another version). One per process.
Public Function OpenSharedBlock(Name As String, ByVal Size As Long, ByVal Create As Boolean) As LongPtr
  Dim p() As Byte, f As String, fd As Long, a As LongPtr
  f = GetTempFolder()
  If (Len(f) = 0) Or (m_BlockFd <> 0) Then Exit Function
  Call BytesOf((f & Name & ".shared"), p)
  fd = c_open(VarPtr(p(0)), IIf(Create, (O_USUAL Or O_CREAT), O_USUAL), MODE_PRIVATE)
  If fd = -1 Then Exit Function
  If Create Then
    If c_flock(fd, (LOCK_EX Or LOCK_NB)) = 0 Then
      'Nobody uses it: start with an empty one.
      Call c_ftruncate(fd, 0)
      Call c_ftruncate(fd, Size)
    End If
  End If
  Do While c_flock(fd, LOCK_SH) <> 0
    If Err.LastDllError <> EINTR Then Exit Do
  Loop
  If c_lseek(fd, 0, 2) >= Size Then
    a = c_mmap(0, Size, 3, 1, fd, 0)      'read and write; shared
    If a <> -1 Then
      m_BlockFd = fd
      m_BlockSize = Size
      OpenSharedBlock = a
      Exit Function
    End If
  End If
  Call c_close(fd)
End Function

Public Sub CloseSharedBlock(ByVal Address As LongPtr)
  If Address <> 0 Then Call c_munmap(Address, m_BlockSize)
  If m_BlockFd <> 0 Then Call c_close(m_BlockFd)
  m_BlockFd = 0
End Sub

'--- Files ---

'Writes Text as a Unicode (UTF-16) file with a byte order mark, as on Windows: a jobs file works on both systems. It gets
'its name when it is complete, so nobody reads half of it.
Public Function WriteUnicodeFile(FileName As String, Text As String) As Boolean
  Dim h As LongPtr, s As String, t As String, ok As Boolean
  t = (FileName & ".part")
  h = OpenToWrite(t, False)
  If h = NO_HANDLE Then Exit Function
  s = (ChrW$(&HFEFF&) & Text)
  ok = WriteAt(h, 0, StrPtr(s), LenB(s))
  CloseFile h
  If ok Then ok = RenameFile(t, FileName, True)
  If ok = False Then Call RemoveFile(t)
  WriteUnicodeFile = ok
End Function

'A file's bytes, Count of them. False when it can't be read or is too large.
Private Function ReadFileBytes(FileName As String, Bytes() As Byte, Count As Long) As Boolean
  Dim h As LongPtr, i As FILE_INFO
  Count = 0
  h = OpenToRead(FileName, False)
  If h = NO_HANDLE Then Exit Function
  If GetFileInfo(FileName, i) Then
    If SizeInBytes(i.Size) <= MAX_JOBFILE_BYTES Then
      ReDim Bytes(0 To CLng(SizeInBytes(i.Size)))
      ReadFileBytes = ReadAt(h, 0, VarPtr(Bytes(0)), UBound(Bytes), Count)
      Bytes(Count) = 0
    End If
  End If
  CloseFile h
End Function

'Count bytes of UTF-16 from Start as text.
Private Function WideText(Bytes() As Byte, ByVal Start As Long, ByVal Count As Long) As String
  Dim s As String
  If Count < 2 Then Exit Function
  s = String$((Count \ 2), vbNullChar)
  CopyMemory ByVal StrPtr(s), Bytes(Start), LenB(s)
  WideText = s
End Function

'Reads a file written by WriteUnicodeFile into Text.
Public Function ReadUnicodeFile(FileName As String, Text As String) As Boolean
  Dim b() As Byte, n As Long
  Text = ""
  If ReadFileBytes(FileName, b, n) = False Then Exit Function
  Text = WideText(b, 0, n)
  If Left$(Text, 1) = ChrW$(&HFEFF&) Then Text = Mid$(Text, 2)
  ReadUnicodeFile = True
End Function

'Reads a text file that may also have been saved by an editor: UTF-16 with its mark, or UTF-8 with or without its mark.
'False when the file can't be read (or is missing).
Public Function ReadTextFile(FileName As String, Text As String) As Boolean
  Dim b() As Byte, n As Long
  Text = ""
  If ReadFileBytes(FileName, b, n) = False Then Exit Function
  ReadTextFile = True
  If n = 0 Then Exit Function
  If (n >= 2) And (b(0) = &HFF) And (b(1) = &HFE) Then
    Text = WideText(b, 2, (n - 2))
  ElseIf (n >= 3) And (b(0) = &HEF) And (b(1) = &HBB) And (b(2) = &HBF) Then
    Text = TextAt(VarPtr(b(3)))
  Else
    Text = TextAt(VarPtr(b(0)))
  End If
End Function

Public Function DeleteUnicodeFile(FileName As String) As Boolean
  DeleteUnicodeFile = RemoveFile(FileName)
End Function
