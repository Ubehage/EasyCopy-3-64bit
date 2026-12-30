Attribute VB_Name = "modProcess"
Option Explicit

'Processes, pipes and Unicode files for the three roles of EasyCopy-64bit's one EXE (WORKPLAN, Process model):
'the command line, starting the launcher (with admin rights: the one UAC prompt) and the workers, the pipe
'from a main window to the launcher (a byte pipe carrying lines of Unicode text, each ended by vbLf), and
'the job orders as Unicode text files.

Global Const ERROR_CANCELLED As Long = 1223   'the user said no to the UAC prompt
Global Const PIPE_PREFIX As String = "\\.\pipe\"     'before the pipe's name

Private Const SYNCHRONIZE As Long = &H100000
Private Const WAIT_TIMEOUT As Long = 258
Private Const ERROR_ACCESS_DENIED As Long = 5
Private Const ERROR_PIPE_CONNECTED As Long = 535

Private Const GENERIC_READ As Long = &H80000000
Private Const GENERIC_WRITE As Long = &H40000000
Private Const FILE_READ_ATTRIBUTES As Long = &H80
Private Const FILE_SHARE_ALL As Long = &H7      'read, write and delete
Private Const CREATE_ALWAYS As Long = 2
Private Const OPEN_EXISTING As Long = 3
Private Const FILE_FLAG_BACKUP_SEMANTICS As Long = &H2000000
Private Const INVALID_HANDLE_VALUE As Long = -1

Private Const PIPE_ACCESS_OUTBOUND As Long = &H2
Private Const FILE_FLAG_FIRST_PIPE_INSTANCE As Long = &H80000
Private Const PIPE_TYPE_BYTE As Long = &H0
Private Const PIPE_WAIT As Long = &H0
Private Const PIPE_NOWAIT As Long = &H1
Private Const PIPE_REJECT_REMOTE_CLIENTS As Long = &H8

Private Const SEE_MASK_NOCLOSEPROCESS As Long = &H40
Private Const SW_HIDE As Long = 0

Private Const MAX_JOBFILE_BYTES As Long = 16777216   'a job order is never near this size

Private Type SHELLEXECUTEINFO
  cbSize As Long
  fMask As Long
  hWnd As LongPtr
  lpVerb As LongPtr
  lpFile As LongPtr
  lpParameters As LongPtr
  lpDirectory As LongPtr
  nShow As Long
  hInstApp As LongPtr
  lpIDList As LongPtr
  lpClass As LongPtr
  hkeyClass As LongPtr
  dwHotKey As Long
  hIcon As LongPtr
  hProcess As LongPtr
End Type

Private Type STARTUPINFO
  cb As Long
  lpReserved As LongPtr
  lpDesktop As LongPtr
  lpTitle As LongPtr
  dwX As Long
  dwY As Long
  dwXSize As Long
  dwYSize As Long
  dwXCountChars As Long
  dwYCountChars As Long
  dwFillAttribute As Long
  dwFlags As Long
  wShowWindow As Integer
  cbReserved2 As Integer
  lpReserved2 As LongPtr
  hStdInput As LongPtr
  hStdOutput As LongPtr
  hStdError As LongPtr
End Type

Private Type PROCESS_INFORMATION
  hProcess As LongPtr
  hThread As LongPtr
  dwProcessId As Long
  dwThreadId As Long
End Type

Private Type MEMORY_BASIC_INFORMATION   'the 64-bit layout
  BaseAddress As LongPtr
  AllocationBase As LongPtr
  AllocationProtect As Long
  PartitionId As Integer
  RegionSize As LongPtr
  State As Long
  Protect As Long
  lType As Long
End Type

Private Declare Function GetCommandLineW Lib "kernel32" () As LongPtr
Private Declare Function CommandLineToArgvW Lib "shell32" (ByVal lpCmdLine As LongPtr, pNumArgs As Long) As LongPtr
Private Declare Function LocalFree Lib "kernel32" (ByVal hMem As LongPtr) As LongPtr
Private Declare Function lstrlenW Lib "kernel32" (ByVal lpString As LongPtr) As Long
Private Declare Function GetModuleFileNameW Lib "kernel32" (ByVal hModule As LongPtr, ByVal lpFilename As LongPtr, ByVal nSize As Long) As Long
Private Declare Function GetTempPathW Lib "kernel32" (ByVal nBufferLength As Long, ByVal lpBuffer As LongPtr) As Long
Private Declare Function GetVersion Lib "kernel32" () As Long
Private Declare Function OpenProcess Lib "kernel32" (ByVal dwDesiredAccess As Long, ByVal bInheritHandle As Long, ByVal dwProcessId As Long) As LongPtr
Private Declare Function WaitForSingleObject Lib "kernel32" (ByVal hHandle As LongPtr, ByVal dwMilliseconds As Long) As Long
Private Declare Function GetProcessId Lib "kernel32" (ByVal Process As LongPtr) As Long
Private Declare Function ShellExecuteExW Lib "shell32" (lpExecInfo As SHELLEXECUTEINFO) As Long
Private Declare Function CreateProcessW Lib "kernel32" (ByVal lpApplicationName As LongPtr, ByVal lpCommandLine As LongPtr, ByVal lpProcessAttributes As LongPtr, ByVal lpThreadAttributes As LongPtr, ByVal bInheritHandles As Long, ByVal dwCreationFlags As Long, ByVal lpEnvironment As LongPtr, ByVal lpCurrentDirectory As LongPtr, lpStartupInfo As STARTUPINFO, lpProcessInformation As PROCESS_INFORMATION) As Long

Private Declare Function CreateNamedPipeW Lib "kernel32" (ByVal lpName As LongPtr, ByVal dwOpenMode As Long, ByVal dwPipeMode As Long, ByVal nMaxInstances As Long, ByVal nOutBufferSize As Long, ByVal nInBufferSize As Long, ByVal nDefaultTimeOut As Long, ByVal lpSecurityAttributes As LongPtr) As LongPtr
Private Declare Function ConnectNamedPipe Lib "kernel32" (ByVal hNamedPipe As LongPtr, ByVal lpOverlapped As LongPtr) As Long
Private Declare Function SetNamedPipeHandleState Lib "kernel32" (ByVal hNamedPipe As LongPtr, lpMode As Long, ByVal lpMaxCollectionCount As LongPtr, ByVal lpCollectDataTimeout As LongPtr) As Long
Private Declare Function PeekNamedPipe Lib "kernel32" (ByVal hNamedPipe As LongPtr, ByVal lpBuffer As LongPtr, ByVal nBufferSize As Long, ByVal lpBytesRead As LongPtr, lpTotalBytesAvail As Long, ByVal lpBytesLeftThisMessage As LongPtr) As Long
Private Declare Function GetNamedPipeClientProcessId Lib "kernel32" (ByVal Pipe As LongPtr, ClientProcessId As Long) As Long
Private Declare Function GetNamedPipeServerProcessId Lib "kernel32" (ByVal Pipe As LongPtr, ServerProcessId As Long) As Long

Private Declare Function CreateFileW Lib "kernel32" (ByVal lpFileName As LongPtr, ByVal dwDesiredAccess As Long, ByVal dwShareMode As Long, ByVal lpSecurityAttributes As LongPtr, ByVal dwCreationDisposition As Long, ByVal dwFlagsAndAttributes As Long, ByVal hTemplateFile As LongPtr) As LongPtr
Private Declare Function ReadFile Lib "kernel32" (ByVal hFile As LongPtr, ByVal lpBuffer As LongPtr, ByVal nNumberOfBytesToRead As Long, lpNumberOfBytesRead As Long, ByVal lpOverlapped As LongPtr) As Long
Private Declare Function WriteFile Lib "kernel32" (ByVal hFile As LongPtr, ByVal lpBuffer As LongPtr, ByVal nNumberOfBytesToWrite As Long, lpNumberOfBytesWritten As Long, ByVal lpOverlapped As LongPtr) As Long
Private Declare Function GetFileSizeEx Lib "kernel32" (ByVal hFile As LongPtr, lpFileSize As Currency) As Long
Private Declare Function DeleteFileW Lib "kernel32" (ByVal lpFileName As LongPtr) As Long
Private Declare Function MultiByteToWideChar Lib "kernel32" (ByVal CodePage As Long, ByVal dwFlags As Long, ByVal lpMultiByteStr As LongPtr, ByVal cbMultiByte As Long, ByVal lpWideCharStr As LongPtr, ByVal cchWideChar As Long) As Long

Private Declare Function CreateFileMappingW Lib "kernel32" (ByVal hFile As LongPtr, ByVal lpFileMappingAttributes As LongPtr, ByVal flProtect As Long, ByVal dwMaximumSizeHigh As Long, ByVal dwMaximumSizeLow As Long, ByVal lpName As LongPtr) As LongPtr
Private Declare Function OpenFileMappingW Lib "kernel32" (ByVal dwDesiredAccess As Long, ByVal bInheritHandle As Long, ByVal lpName As LongPtr) As LongPtr
Private Declare Function MapViewOfFile Lib "kernel32" (ByVal hFileMappingObject As LongPtr, ByVal dwDesiredAccess As Long, ByVal dwFileOffsetHigh As Long, ByVal dwFileOffsetLow As Long, ByVal dwNumberOfBytesToMap As LongPtr) As LongPtr
Private Declare Function UnmapViewOfFile Lib "kernel32" (ByVal lpBaseAddress As LongPtr) As Long
Private Declare Function VirtualQuery Lib "kernel32" (ByVal lpAddress As LongPtr, lpBuffer As MEMORY_BASIC_INFORMATION, ByVal dwLength As LongPtr) As LongPtr

Private Const PAGE_READWRITE As Long = &H4&
Private Const FILE_MAP_ALL_ACCESS As Long = &HF001F
Private Const CP_ACP As Long = 0
Private Const CP_UTF8 As Long = 65001
Private Const MB_ERR_INVALID_CHARS As Long = &H8

Dim m_hBlock As LongPtr      'the shared memory

'--- Command line and system ---

'The command line, split as Windows splits it (Unicode). Item 0 is the program.
Public Function GetArguments() As String()
  Dim p As LongPtr, n As Long, i As Long, a As LongPtr, s() As String
  p = CommandLineToArgvW(GetCommandLineW(), n)
  If (p = 0) Or (n < 1) Then
    ReDim s(0 To 0)
  Else
    ReDim s(0 To (n - 1))
    For i = 0 To (n - 1)
      CopyMemory a, ByVal (p + (i * LenB(a))), LenB(a)
      s(i) = PointerToString(a)
    Next
    Call LocalFree(p)
  End If
  GetArguments = s
End Function

Private Function PointerToString(ByVal p As LongPtr) As String
  Dim n As Long, s As String
  If p = 0 Then Exit Function
  n = lstrlenW(p)
  If n > 0 Then
    s = String$(n, vbNullChar)
    CopyMemory ByVal StrPtr(s), ByVal p, (n * 2)
  End If
  PointerToString = s
End Function

'In quotes, for a command line. Text must not end with a backslash (it would escape the quote).
Public Function QuoteArgument(Text As String) As String
  QuoteArgument = (Chr$(34) & Text & Chr$(34))
End Function

Public Function GetExePath() As String
  Dim s As String, n As Long
  s = String$(32768, vbNullChar)
  n = GetModuleFileNameW(0, StrPtr(s), 32768)
  GetExePath = Left$(s, n)
End Function

'The user's folder for temporary files, ending with a backslash.
Public Function GetTempFolder() As String
  Dim s As String, n As Long
  s = String$(1024, vbNullChar)
  n = GetTempPathW(1024, StrPtr(s))
  s = Left$(s, n)
  If (Len(s) > 0) And (Right$(s, 1) <> "\") Then s = (s & "\")
  GetTempFolder = s
End Function

'Windows Vista or later: UAC, and the pipe functions that tell the process at the other end.
Public Function IsVistaOrLater() As Boolean
  IsVistaOrLater = ((GetVersion() And &HFF&) >= 6)
End Function

'--- Processes ---

Public Function IsProcessRunning(ByVal ProcessID As Long) As Boolean
  Dim h As LongPtr
  If ProcessID = 0 Then Exit Function
  h = OpenProcess(SYNCHRONIZE, 0, ProcessID)
  If h = 0 Then
    'A process that runs but may not be opened by this one (another user's) still runs.
    IsProcessRunning = (Err.LastDllError = ERROR_ACCESS_DENIED)
  Else
    IsProcessRunning = (WaitForSingleObject(h, 0) = WAIT_TIMEOUT)
    Call CloseHandle(h)
  End If
End Function

'A handle to watch a process with (HasProcessEnded), or 0. Close it with CloseHandle.
Public Function OpenProcessToWatch(ByVal ProcessID As Long) As LongPtr
  If ProcessID = 0 Then Exit Function
  OpenProcessToWatch = OpenProcess(SYNCHRONIZE, 0, ProcessID)
End Function

Public Function HasProcessEnded(ByVal hProcess As LongPtr) As Boolean
  If hProcess = 0 Then Exit Function
  HasProcessEnded = (WaitForSingleObject(hProcess, 0) <> WAIT_TIMEOUT)
End Function

Public Function GetProcessIdOf(ByVal hProcess As LongPtr) As Long
  If hProcess = 0 Then Exit Function
  GetProcessIdOf = GetProcessId(hProcess)
End Function

'Main window: starts this EXE with Parameters and admin rights. On Vista and later Windows asks the user
'(UAC); on XP there is nothing to ask for, and "runas" would open XP's "Run as" dialog instead. Returns
'the process handle, or 0 and LastError (ERROR_CANCELLED: the user said no). Waits while the prompt shows.
Public Function StartElevated(Parameters As String, ByVal hWndOwner As LongPtr, LastError As Long) As LongPtr
  Dim sei As SHELLEXECUTEINFO, sVerb As String, sFile As String, sParams As String
  If IsVistaOrLater() Then sVerb = "runas" Else sVerb = "open"
  sFile = GetExePath()
  sParams = Parameters
  With sei
    .cbSize = LenB(sei)
    .fMask = SEE_MASK_NOCLOSEPROCESS
    .hWnd = hWndOwner
    .lpVerb = StrPtr(sVerb)
    .lpFile = StrPtr(sFile)
    .lpParameters = StrPtr(sParams)
    .nShow = SW_HIDE
  End With
  LastError = 0
  If ShellExecuteExW(sei) <> 0 Then
    StartElevated = sei.hProcess
  Else
    LastError = Err.LastDllError
  End If
End Function

'Starts this EXE with Parameters, with the same rights as this process. Returns the process handle and
'ProcessID, or 0.
Public Function StartProcess(Parameters As String, ProcessID As Long) As LongPtr
  Dim si As STARTUPINFO, pi As PROCESS_INFORMATION, sExe As String, sCmd As String
  sExe = GetExePath()
  sCmd = (QuoteArgument(sExe) & " " & Parameters)
  si.cb = LenB(si)
  If CreateProcessW(StrPtr(sExe), StrPtr(sCmd), 0, 0, 0, 0, 0, 0, si, pi) <> 0 Then
    Call CloseHandle(pi.hThread)
    ProcessID = pi.dwProcessId
    StartProcess = pi.hProcess
  End If
End Function

'--- The pipe from a main window to the launcher ---

'Main window: makes the pipe, in non-blocking mode until the launcher has connected (PipeConnected).
'FILE_FLAG_FIRST_PIPE_INSTANCE: fails if a pipe of that name exists already. Returns the handle, or 0.
Public Function CreatePipeServer(PipeName As String) As LongPtr
  Dim m As Long, h As LongPtr
  m = (PIPE_TYPE_BYTE Or PIPE_NOWAIT)
  If IsVistaOrLater() Then m = (m Or PIPE_REJECT_REMOTE_CLIENTS)
  h = CreateNamedPipeW(StrPtr(PipeName), (PIPE_ACCESS_OUTBOUND Or FILE_FLAG_FIRST_PIPE_INSTANCE), m, 1, 65536, 0, 0, 0)
  If h = INVALID_HANDLE_VALUE Then h = 0
  CreatePipeServer = h
End Function

'Main window: True once a process has opened the pipe and it is ExpectedProcessID (Vista and later; XP
'can't tell). The pipe then blocks on writes again. A pipe another process has opened stays False.
Public Function PipeConnected(ByVal hPipe As LongPtr, ByVal ExpectedProcessID As Long) As Boolean
  Dim pid As Long, m As Long
  If hPipe = 0 Then Exit Function
  If ConnectNamedPipe(hPipe, 0) <> 0 Then Exit Function
  If Err.LastDllError <> ERROR_PIPE_CONNECTED Then Exit Function
  If IsVistaOrLater() Then
    If GetNamedPipeClientProcessId(hPipe, pid) = 0 Then Exit Function
    If pid <> ExpectedProcessID Then Exit Function
  End If
  m = PIPE_WAIT
  Call SetNamedPipeHandleState(hPipe, m, 0, 0)
  PipeConnected = True
End Function

'Main window: sends one line. False when the pipe is broken (the launcher has ended).
Public Function WritePipeLine(ByVal hPipe As LongPtr, Line As String) As Boolean
  Dim s As String, n As Long
  If hPipe = 0 Then Exit Function
  s = (Line & vbLf)
  If WriteFile(hPipe, StrPtr(s), LenB(s), n, 0) = 0 Then Exit Function
  WritePipeLine = (n = LenB(s))
End Function

'Launcher: opens a main window's pipe, if that main window (ExpectedProcessID) made it. Returns the
'handle, or 0.
Public Function OpenPipeClient(PipeName As String, ByVal ExpectedProcessID As Long) As LongPtr
  Dim h As LongPtr, pid As Long
  h = CreateFileW(StrPtr(PipeName), GENERIC_READ, 0, 0, OPEN_EXISTING, 0, 0)
  If h = INVALID_HANDLE_VALUE Then Exit Function
  If IsVistaOrLater() Then
    If GetNamedPipeServerProcessId(h, pid) = 0 Then pid = -1
    If pid <> ExpectedProcessID Then
      Call CloseHandle(h)
      Exit Function
    End If
  End If
  OpenPipeClient = h
End Function

'Launcher: adds the complete lines that have arrived to Lines (Buffer keeps a line not yet complete),
'without waiting. False when the pipe is broken (the main window has ended or closed it).
Public Function ReadPipeLines(ByVal hPipe As LongPtr, Buffer As String, Lines As Collection) As Boolean
  Dim n As Long, r As Long, s As String, p As Long
  If PeekNamedPipe(hPipe, 0, 0, 0, n, 0) = 0 Then Exit Function
  n = (n And (Not 1))
  If n > 0 Then
    s = String$((n \ 2), vbNullChar)
    If ReadFile(hPipe, StrPtr(s), n, r, 0) = 0 Then Exit Function
    Buffer = (Buffer & Left$(s, (r \ 2)))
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
  Dim n As String, a As LongPtr, mbi As MEMORY_BASIC_INFORMATION
  If m_hBlock <> 0 Then Exit Function
  n = ("Local\" & Name)
  If Create Then
    m_hBlock = CreateFileMappingW(INVALID_HANDLE_VALUE, 0, PAGE_READWRITE, 0, Size, StrPtr(n))
  Else
    m_hBlock = OpenFileMappingW(FILE_MAP_ALL_ACCESS, 0, StrPtr(n))
  End If
  If m_hBlock = 0 Then Exit Function
  a = MapViewOfFile(m_hBlock, FILE_MAP_ALL_ACCESS, 0, 0, 0)
  If a <> 0 Then
    If VirtualQuery(a, mbi, LenB(mbi)) <> 0 Then
      If mbi.RegionSize >= Size Then OpenSharedBlock = a
    End If
  End If
  If OpenSharedBlock = 0 Then CloseSharedBlock a
End Function

Public Sub CloseSharedBlock(ByVal Address As LongPtr)
  If Address <> 0 Then Call UnmapViewOfFile(Address)
  If m_hBlock <> 0 Then Call CloseHandle(m_hBlock)
  m_hBlock = 0
End Sub

'--- Files ---

'Writes Text as a Unicode (UTF-16) file with a byte order mark.
Public Function WriteUnicodeFile(FileName As String, Text As String) As Boolean
  Dim h As LongPtr, n As Long, bom As Long, ok As Boolean
  h = CreateFileW(StrPtr(FileName), GENERIC_WRITE, 0, 0, CREATE_ALWAYS, 0, 0)
  If h = INVALID_HANDLE_VALUE Then Exit Function
  bom = &HFEFF&
  ok = (WriteFile(h, VarPtr(bom), 2, n, 0) <> 0)
  If ok And (Len(Text) > 0) Then
    ok = (WriteFile(h, StrPtr(Text), LenB(Text), n, 0) <> 0)
    If ok Then ok = (n = LenB(Text))
  End If
  Call CloseHandle(h)
  WriteUnicodeFile = ok
End Function

'Reads a file written by WriteUnicodeFile into Text.
Public Function ReadUnicodeFile(FileName As String, Text As String) As Boolean
  Dim h As LongPtr, sz As Currency, n As Long, r As Long, s As String
  Text = ""
  h = CreateFileW(StrPtr(FileName), GENERIC_READ, FILE_SHARE_ALL, 0, OPEN_EXISTING, 0, 0)
  If h = INVALID_HANDLE_VALUE Then Exit Function
  If GetFileSizeEx(h, sz) <> 0 Then
    If (sz * 10000@) <= MAX_JOBFILE_BYTES Then
      n = CLng(sz * 10000@)
      n = (n And (Not 1))
      If n = 0 Then
        ReadUnicodeFile = True
      Else
        s = String$((n \ 2), vbNullChar)
        If ReadFile(h, StrPtr(s), n, r, 0) <> 0 Then
          s = Left$(s, (r \ 2))
          If Left$(s, 1) = ChrW$(&HFEFF&) Then s = Mid$(s, 2)
          Text = s
          ReadUnicodeFile = True
        End If
      End If
    End If
  End If
  Call CloseHandle(h)
End Function

'Reads a text file that may also have been saved by an editor: Unicode (UTF-16 with its mark), UTF-8 (with
'or without its mark) or ANSI. False when the file can't be read (or is missing).
Public Function ReadTextFile(FileName As String, Text As String) As Boolean
  Dim h As LongPtr, sz As Currency, n As Long, r As Long, b() As Byte, s As String, k As Long, st As Long
  Text = ""
  h = CreateFileW(StrPtr(FileName), GENERIC_READ, FILE_SHARE_ALL, 0, OPEN_EXISTING, 0, 0)
  If h = INVALID_HANDLE_VALUE Then Exit Function
  If GetFileSizeEx(h, sz) <> 0 Then
    If (sz * 10000@) <= MAX_JOBFILE_BYTES Then
      n = CLng(sz * 10000@)
      If n = 0 Then
        ReadTextFile = True
      Else
        ReDim b(0 To (n - 1))
        If ReadFile(h, VarPtr(b(0)), n, r, 0) <> 0 Then
          If (r >= 2) And (b(0) = &HFF) And (b(1) = &HFE) Then
            k = ((r - 2) \ 2)
            If k > 0 Then
              s = String$(k, vbNullChar)
              CopyMemory ByVal StrPtr(s), b(2), (k * 2)
            End If
            Text = s
          Else
            If (r >= 3) And (b(0) = &HEF) And (b(1) = &HBB) And (b(2) = &HBF) Then st = 3
            If r > st Then
              Text = BytesToText(b, st, (r - st), CP_UTF8, MB_ERR_INVALID_CHARS)
              If (Len(Text) = 0) And (st = 0) Then Text = BytesToText(b, 0, r, CP_ACP, 0)
            End If
          End If
          ReadTextFile = True
        End If
      End If
    End If
  End If
  Call CloseHandle(h)
End Function

Private Function BytesToText(b() As Byte, ByVal Start As Long, ByVal Count As Long, ByVal CodePage As Long, ByVal Flags As Long) As String
  Dim n As Long, s As String
  n = MultiByteToWideChar(CodePage, Flags, VarPtr(b(Start)), Count, 0, 0)
  If n < 1 Then Exit Function
  s = String$(n, vbNullChar)
  n = MultiByteToWideChar(CodePage, Flags, VarPtr(b(Start)), Count, StrPtr(s), n)
  If n < 1 Then Exit Function
  BytesToText = Left$(s, n)
End Function

Public Function DeleteUnicodeFile(FileName As String) As Boolean
  DeleteUnicodeFile = (DeleteFileW(StrPtr(FileName)) <> 0)
End Function

'The size of a file as a raw 64-bit count in a Currency (x 10000 = bytes), or -1 when it can't be read.
'Opens the file only to read its attributes: nothing is read or changed.
Public Function GetFileSize64(FileName As String) As Currency
  Dim h As LongPtr, sz As Currency
  GetFileSize64 = -1
  h = CreateFileW(StrPtr(FileName), FILE_READ_ATTRIBUTES, FILE_SHARE_ALL, 0, OPEN_EXISTING, FILE_FLAG_BACKUP_SEMANTICS, 0)
  If h = INVALID_HANDLE_VALUE Then Exit Function
  If GetFileSizeEx(h, sz) <> 0 Then GetFileSize64 = sz
  Call CloseHandle(h)
End Function
