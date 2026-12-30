Attribute VB_Name = "modRun"
Option Explicit

'Runs a copy job in the worker (T2.2): the sources of modJob, one after another.
'  - A folder is copied into its target as a whole (Target\Name), with its subfolders if asked; a file into
'    the target folder. Folder links (junctions, symbolic links) are not followed: they
'    can point back up the tree. They are named in the log.
'  - Before copying, the job is counted (files and bytes, the same walk) so the progress has totals.
'  - Overwrite off: an existing target is a question (COPYERR_TARGETEXISTS). "Only missing or newer": a
'    file whose target exists is copied only if the source was written later (2 s tolerance, FAT) or the
'    sizes differ (a cut-off copy).
'  - "Delete source": a source file is deleted once it is copied whole; a file cut off by a read error
'    only with "delete even after errors", and if the cut copy was kept; a file that was not copied, never. Source folders are removed
'    when they are empty afterwards.
'  - "Delete source" on the same volume moves each file by a rename (T6.2, MoveSourceFile): no data is read
'    or written; any failure falls back to copy and delete.
'  - A file is never copied onto itself (SameFile), a folder never into itself. A target that is the only copy of an
'    earlier file of this job (its source is deleted) is not replaced (OnlyCopy). A source that was changed while it was
'    copied is not deleted (RemoveSource).
'  - Linux: with "Delete source" the links to files are copied before the files they may point to are gone (CopyLinks).
'  - "Verify after copy" (T6.3): each copy is read back and compared (modCopy); a difference is an error
'    (COPYERR_VERIFY), and a copy kept by Ignore does not delete its source unless "even after errors".
'  - Folders get the source's timestamps and attributes after their content.
'  - Failures go to RunError: answered at once with "ignore errors" (never Retry, so nothing waits or
'    loops), else asked through the worker's window. Each is counted, and written once to the job's error
'    log when it has one (JobLogErrors: a file the user picked, Unicode text), with the cut-off points.
'The worker's window calls RunJob and reads the Run* counters for its progress; RunStop stops the job,
'RunPause holds it (Tick), RunIgnoreAll answers every failure from then on (T3.2).

Public Const RUN_DONE As Long = 0
Public Const RUN_STOPPED As Long = 1
Public Const RUN_CANCELLED As Long = 2

Global RunStop As Boolean           'set by the window (Stop): the job ends after the current block
Global RunIgnoreAll As Boolean      'every failure answered automatically, for all sources (T3.2 toggles it)
Global RunCounting As Boolean       'the job is still being counted
Global RunFilesTotal As Long
Global RunBytesTotal As Currency    'raw
Global RunFilesDone As Long         'files handled (copied, skipped or failed)
Global RunFilesCopied As Long
Global RunFilesSkipped As Long      'up to date, existing and not overwritten, or skipped after an error
Global RunBytesDone As Currency     'raw
Global RunErrors As Long
Global RunBytesLost As Currency     'raw
Global RunCurrentFile As String
Global RunCurrentSize As Currency   'raw: the current file's size (for the error dialog)
Global RunCurrentDone As Currency   'raw: bytes of the current file copied so far (T3.2)
Global RunPause As Boolean          'set by the window (Pause): the job waits at the next block (T3.2)
Global RunFilesCutOff As Long       'files cut off at a read error (D8)
Global RunLastError As String       'the last failure, one line (T3.2)
Global RunLogFile As String         'the error log written last, "" = none yet
Global RunWithVerify As Boolean     'a source has "verify after copy": its bytes count twice in the totals (T6.3)
Global RunVerifyDone As Currency    'raw: bytes of the current file read back and compared so far (T6.3)
Global RunFilesDiffer As Long       'files whose copy differs from the source, kept by Ignore (T6.3)

Private Const TICK_MS As Long = 50          'DoEvents at most this often while copying
Private Const FLUSH_RAW As Currency = 3355.4432@   'small files' bytes between two FlushTarget: 32 MB
Private Const KEY_PRIME1 As LongLong = 2147483647^
Private Const KEY_PRIME2 As LongLong = 2147483629^
Private Const RUN_KINDS As Long = 11        'COPYERR_* kinds 1 to 11

'One entry of a listed folder.
Private Type RN_ENTRY
  Name As String
  Info As FILE_INFO
End Type

Dim m_Client As ICopyClient
Dim m_Src As JOB_SOURCE            'the source being copied
Dim m_LogFolder As String          'its target folder
Dim m_BytesBase As Currency        'RunBytesDone before the current file
Dim m_LastTick As Long
Dim m_Cancelled As Boolean         'Cancel job was answered
Dim m_KindAnswer(1 To RUN_KINDS) As Long   'per COPYERR_* kind: the answer given for all of them, 0 = ask
Dim m_AllAnswer As Long            'the error dialog's "all errors": that answer for every error that has it, 0 = ask
Dim m_NoRename As Boolean          'this source's target is on another volume: no move by rename (T6.2)
Dim m_Root As String               'what this source becomes: its target folder and name
Dim m_HasLinks() As Boolean        'per source: links to files were counted in it
Dim m_LinksOnly As Boolean         'CopyLinks is running
Dim m_SrcNr As Long                'the source's number in the job
Dim m_Unflushed As Currency        'raw: small files' bytes written since the last FlushTarget
Dim m_Keys() As LongLong           'a set of texts' fingerprints (TextKey), 0 = free: targets that are the only copy, links done
Dim m_KeyCount As Long

'--- The job ---

Public Function RunJob() As Long
  Dim i As Long
  Set m_Client = New clsJobClient
  RunStop = False
  m_Cancelled = False
  RunClearAnswers
  RunFilesTotal = 0
  RunBytesTotal = 0
  RunFilesDone = 0
  RunFilesCopied = 0
  RunFilesSkipped = 0
  RunBytesDone = 0
  RunErrors = 0
  RunBytesLost = 0
  RunFilesCutOff = 0
  RunCurrentDone = 0
  RunCurrentSize = 0
  RunCurrentFile = ""
  RunLastError = ""
  RunLogFile = ""
  RunVerifyDone = 0
  RunFilesDiffer = 0
  RunWithVerify = False
  For i = 1 To JobSourceCount
    If JobSources(i).Verify Then RunWithVerify = True
  Next
  ReDim m_Keys(0 To 1023)
  m_KeyCount = 0
  m_LinksOnly = False
  m_Unflushed = 0
  ReDim m_HasLinks(0 To JobSourceCount)
  'Count first, so the progress has totals.
  RunCounting = True
  For i = 1 To JobSourceCount
    CountSource JobSources(i), m_HasLinks(i)
    If RunStop Then Exit For
  Next
  RunCounting = False
  For i = 1 To JobSourceCount
    If RunStop Or m_Cancelled Then Exit For
    m_Src = JobSources(i)
    m_SrcNr = i
    m_LogFolder = StripSlash(m_Src.Target)
    m_NoRename = False
    CopySource m_HasLinks(i)
    If RunStop = False Then FlushSmall
  Next
  CopyCleanup
  Set m_Client = Nothing
  If m_Cancelled Then
    RunJob = RUN_CANCELLED
  ElseIf RunStop Then
    RunJob = RUN_STOPPED
  Else
    RunJob = RUN_DONE
  End If
End Function

Private Sub CopySource(ByVal HasLinks As Boolean)
  Dim src As String, dst As String, e As RN_ENTRY, ans As Long
  src = StripSlash(m_Src.Path)
  If Len(m_LogFolder) = 0 Then
    Call RunError(COPYERR_CREATEFOLDER, "(no target)", 0, ERR_NOT_FOUND)
    Exit Sub
  End If
  e.Name = ItemName(src)
  dst = JoinPath(m_LogFolder, e.Name)
  m_Root = dst
  Do
    If GetFileInfo(src, e.Info) Then Exit Do
    ans = CopyAsk(m_Client, COPYERR_OPENSOURCE, src, 0, FileError)
    If ans = COPYANSWER_CANCELJOB Then m_Cancelled = True
    If ans <> COPYANSWER_RETRY Then Exit Sub
  Loop
  If MakeFolderTree(m_LogFolder) = False Then Exit Sub
  If (e.Info.Attributes And FILE_ATTRIBUTE_DIRECTORY) = 0 Then
    CopyFile src, dst, e
  Else
    If HasLinks And m_Src.DeleteSource Then
      m_LinksOnly = True
      CopyLinks src, dst, e.Info
      m_LinksOnly = False
      If RunStop Or m_Cancelled Then Exit Sub
    End If
    CopyFolder src, dst, e.Info
  End If
End Sub

Private Sub CopyFolder(src As String, dst As String, Info As FILE_INFO)
  Dim list() As RN_ENTRY, n As Long, i As Long, itself As Boolean, p As String
  If MakeFolder(dst, FolderMode(Info)) = False Then Exit Sub
  itself = SameFile(src, dst)
  If ListFolder(src, list, n) = False Then Exit Sub
  For i = 1 To n
    If (list(i).Info.Attributes And FILE_ATTRIBUTE_DIRECTORY) = 0 Then
      p = JoinPath(src, list(i).Name)
      If (HasKey(LinkKey(p, False)) = False) Or (IsLink(p) = False) Then      '(another program may have put a file there meanwhile)
        CopyFile p, JoinPath(dst, list(i).Name), list(i)
      ElseIf HasKey(LinkKey(p, True)) Then
        Call DeleteSourceFile(p)      'CopyLinks has copied it
      End If
      If RunStop Or m_Cancelled Then Exit Sub
    End If
  Next
  If m_Src.Subfolders Then
    For i = 1 To n
      If (list(i).Info.Attributes And FILE_ATTRIBUTE_DIRECTORY) <> 0 Then
        p = JoinPath(src, list(i).Name)
        If (list(i).Info.Attributes And FILE_ATTRIBUTE_REPARSE_POINT) <> 0 Then
          WriteLog ("Not followed (a folder link): " & p)
        ElseIf SameFile(p, m_Root) Then
          WriteLog ("Not copied into itself (the target): " & p)
        Else
          CopyFolder p, JoinPath(dst, list(i).Name), list(i).Info
          If RunStop Or m_Cancelled Then Exit Sub
        End If
      End If
    Next
  End If
  If itself Then Exit Sub
  SetFolderInfo dst, Info
  If m_Src.DeleteSource Then DeleteSourceFolder src
End Sub

'The permissions a source folder's copy starts with (0 = the usual ones); SetFolderInfo sets the final ones.
Private Function FolderMode(Info As FILE_INFO) As Long
  If m_Src.ResetAttributes = False Then FolderMode = Info.Mode
End Function

'"Delete source" on Linux: copies the links to files in a source folder; CopyFolder deletes them, when all are copied. A link's
'data is that of the file it points to, and that file (or another link on the way to it) may be one of the source, gone by the
'time the link would be copied.
Private Sub CopyLinks(src As String, dst As String, Info As FILE_INFO)
  Dim list() As RN_ENTRY, n As Long, i As Long, p As String, isFolder As Boolean, linked As Boolean
  'What fails here is asked about when the folder itself is copied.
  If MakeOneFolder(dst, FolderMode(Info)) = False Then Exit Sub
  FolderToDisk FolderAbove(dst)
  If ListFolderQuiet(src, list, n) = False Then Exit Sub
  For i = 1 To n
    p = JoinPath(src, list(i).Name)
    isFolder = ((list(i).Info.Attributes And FILE_ATTRIBUTE_DIRECTORY) <> 0)
    linked = ((list(i).Info.Attributes And FILE_ATTRIBUTE_REPARSE_POINT) <> 0)
    If linked And (isFolder = False) Then
      AddKey LinkKey(p, False)
      CopyFile p, JoinPath(dst, list(i).Name), list(i)
    ElseIf isFolder And (linked = False) And m_Src.Subfolders Then
      If SameFile(p, m_Root) = False Then CopyLinks p, JoinPath(dst, list(i).Name), list(i).Info
    End If
    If RunStop Or m_Cancelled Then Exit Sub
  Next
End Sub

Private Sub CopyFile(src As String, dst As String, Entry As RN_ENTRY)
  Dim r As COPY_RESULT, t As FILE_INFO, ans As Long
  RunCurrentFile = src
  RunCurrentSize = Entry.Info.Size
  RunCurrentDone = 0
  m_BytesBase = RunBytesDone
  If GetFileInfo(dst, t) Then
    If (t.Attributes And FILE_ATTRIBUTE_DIRECTORY) = 0 Then
      If m_Src.OnlyNewer Then
        '20,000,000 x 100 ns = 2 s. A target of another size is copied
        'again whatever its time: a file cut off by a read error keeps its own, newer write time.
        If (Entry.Info.Written <= (t.Written + 20000000)) And (Entry.Info.Size = t.Size) Then
          SkipFile Entry
          Exit Sub
        End If
      End If
      If SameFile(src, dst) Then
        WriteLog ("Not copied (the source and the target are the same file): " & src)
        SkipFile Entry
        Exit Sub
      End If
      If OnlyCopy(dst) Or OnlyCopy(TempName(dst)) Then
        NoteError src, "not copied, the target (or its temporary file) is the only copy of another file of this job (its source is deleted)"
        SkipFile Entry
        Exit Sub
      End If
      If (m_Src.OnlyNewer = False) And (m_Src.Overwrite = False) Then
        ans = RunError(COPYERR_TARGETEXISTS, dst, 0, 0)
        If ans = COPYANSWER_CANCELJOB Then
          m_Cancelled = True
          Exit Sub
        End If
        If ans <> COPYANSWER_OVERWRITE Then
          SkipFile Entry
          Exit Sub
        End If
      End If
    End If
  End If
  'Delete source after: on the same volume the file is moved by a rename instead (T6.2).
  If m_Src.DeleteSource And (m_NoRename = False) Then
    If MoveSourceFile(src, dst, Entry) Then Exit Sub
    If RunStop Or m_Cancelled Then Exit Sub
  End If
  RunVerifyDone = 0
  Call CopyOneFile(src, dst, m_Client, m_Src.ResetAttributes, r, m_Src.Verify, m_Src.DeleteSource)
  If (r.Status = COPYRESULT_STOPPED) Or (r.Status = COPYRESULT_CANCELLED) Then
    'Not done: the progress stays where the file was given up.
    If r.Status = COPYRESULT_STOPPED Then RunStop = True Else m_Cancelled = True
    Exit Sub
  End If
  RunFilesDone = (RunFilesDone + 1)
  RunBytesDone = (m_BytesBase + (Entry.Info.Size * Passes(m_Src.Verify)))
  RunCurrentDone = Entry.Info.Size
  RunBytesLost = (RunBytesLost + r.Lost)
  If r.VerifyFailed Then
    'The copy differs from the source and Ignore kept it (T6.3): it counts as a file with errors.
    RunFilesDiffer = (RunFilesDiffer + 1)
    WriteLog ("The copy differs from the source, kept: " & src)
  End If
  Select Case r.Status
    Case COPYRESULT_DONE
      RunFilesCopied = (RunFilesCopied + 1)
      If m_Src.DeleteSource And ((r.VerifyFailed = False) Or m_Src.DeleteAfterErrors) Then RemoveSource src, dst, r
      If (r.Method = COPYMETHOD_SYSTEM) And (m_Src.DeleteSource = False) Then
        m_Unflushed = (m_Unflushed + r.Size + 0.4096@)
        If m_Unflushed >= FLUSH_RAW Then FlushSmall
      End If
    Case COPYRESULT_CUTOFF
      RunFilesCopied = (RunFilesCopied + 1)
      RunFilesCutOff = (RunFilesCutOff + 1)
      If r.KeptOld Then
        WriteLog ("Cut off at " & Bytes(r.Copied) & " of " & Bytes(r.Size) & " bytes (" & Bytes(r.Lost) & " lost), not kept: the existing target holds as much or more and stays as it was: " & src)
      Else
        WriteLog ("Cut off at " & Bytes(r.Copied) & " of " & Bytes(r.Size) & " bytes (" & Bytes(r.Lost) & " lost): " & src)
      End If
      If m_Src.DeleteSource And m_Src.DeleteAfterErrors And (r.KeptOld = False) Then RemoveSource src, dst, r
    Case COPYRESULT_SKIPPED
      RunFilesSkipped = (RunFilesSkipped + 1)
    Case COPYRESULT_CANCELLED
      m_Cancelled = True
    Case COPYRESULT_STOPPED
      RunStop = True
  End Select
  Tick True
End Sub

Private Sub SkipFile(Entry As RN_ENTRY)
  RunFilesDone = (RunFilesDone + 1)
  RunFilesSkipped = (RunFilesSkipped + 1)
  RunBytesDone = (m_BytesBase + (Entry.Info.Size * Passes(m_Src.Verify)))
  Tick False
End Sub

'Small files stay in the system's cache for a while: brings them to the disk now and then and at the end of a source, so that
'a write that fails is known (on Linux nothing else would tell it). Which file it was is not known, so there is nothing to ask.
Private Sub FlushSmall()
  If m_Unflushed = 0 Then Exit Sub
  m_Unflushed = 0
  If FlushTarget(m_LogFolder) Then Exit Sub
  NoteError m_LogFolder, ("write error, some of the last files may not be complete: " & ErrorText(FileError))
End Sub

'A failure without a question: there is only one thing to do.
Private Sub NoteError(Path As String, Text As String)
  RunErrors = (RunErrors + 1)
  RunLastError = (Path & ": " & Text)
  WriteLog RunLastError
End Sub

'"Delete source after" (T6.2): moves the source file into the target with a rename (RenameFile), which reads and writes no data. An existing target is replaced (the overwrite and
'"only newer" questions are answered before this); read-only, hidden or system go off it first and come back
'when the rename fails. The file keeps its own permissions, owner, compression and times (owner,
'2026-12-23, as a move in Explorer); "Reset attributes" is applied to it. Returns False when it was not
'moved: then it is copied and deleted as before, and that copy asks its own errors. ERR_NOT_SAME_DEVICE
'(another volume) ends the tries for the rest of this source. Nothing is verified: no data was copied.
Private Function MoveSourceFile(src As String, dst As String, Entry As RN_ENTRY) As Boolean
  Dim at As Long, special As Long, e As Long, ans As Long
  If IsLink(src) Then Exit Function      'Linux: its file's data is copied; the link itself would point elsewhere from there
  special = (FILE_ATTRIBUTE_READONLY Or FILE_ATTRIBUTE_HIDDEN Or FILE_ATTRIBUTE_SYSTEM)
  at = GetAttributes(dst)
  If at <> NO_ATTRIBUTES Then
    If (at And FILE_ATTRIBUTE_DIRECTORY) <> 0 Then Exit Function   'a folder of that name: the copy says so
    If (at And special) <> 0 Then Call SetAttributes(dst, (at And (Not special)))
  End If
  If RenameFile(src, dst, (at <> NO_ATTRIBUTES)) = False Then
    e = FileError
    If at <> NO_ATTRIBUTES Then
      If (at And special) <> 0 Then Call SetAttributes(dst, at)
    End If
    If e = ERR_NOT_SAME_DEVICE Then m_NoRename = True
    Exit Function
  End If
  MoveSourceFile = True
  NoteOnlyCopy dst
  If m_Src.ResetAttributes Then
    Do
      If CopyAttributes(dst, Entry.Info, True) Then Exit Do
      ans = RunError(COPYERR_ATTRIBUTES, dst, 0, FileError)
      If ans = COPYANSWER_CANCELJOB Then m_Cancelled = True
      If ans <> COPYANSWER_RETRY Then Exit Do
    Loop
  End If
  RunFilesDone = (RunFilesDone + 1)
  RunFilesCopied = (RunFilesCopied + 1)
  RunBytesDone = (m_BytesBase + (Entry.Info.Size * Passes(m_Src.Verify)))
  RunCurrentDone = Entry.Info.Size
  Tick True
End Function

'--- Counting ---

Private Sub CountSource(Src As JOB_SOURCE, HasLinks As Boolean)
  Dim p As String, info As FILE_INFO
  p = StripSlash(Src.Path)
  m_Root = JoinPath(StripSlash(Src.Target), ItemName(p))
  If GetFileInfo(p, info) = False Then Exit Sub
  If (info.Attributes And FILE_ATTRIBUTE_DIRECTORY) <> 0 Then
    CountFolder p, Src.Subfolders, Src.Verify, HasLinks
  Else
    RunFilesTotal = (RunFilesTotal + 1)
    RunBytesTotal = (RunBytesTotal + (info.Size * Passes(Src.Verify)))
  End If
End Sub

'How often a file's bytes go through the progress: once, or twice with the verify after copy (T6.3).
Private Function Passes(ByVal Verify As Boolean) As Long
  If Verify Then Passes = 2 Else Passes = 1
End Function

Private Sub CountFolder(Path As String, ByVal Subfolders As Boolean, ByVal Verify As Boolean, HasLinks As Boolean)
  Dim list() As RN_ENTRY, n As Long, i As Long, p As String
  If ListFolderQuiet(Path, list, n) = False Then Exit Sub
  For i = 1 To n
    If (list(i).Info.Attributes And FILE_ATTRIBUTE_DIRECTORY) = 0 Then
      RunFilesTotal = (RunFilesTotal + 1)
      RunBytesTotal = (RunBytesTotal + (list(i).Info.Size * Passes(Verify)))
      If LINKS_ARE_FILES And ((list(i).Info.Attributes And FILE_ATTRIBUTE_REPARSE_POINT) <> 0) Then HasLinks = True
    ElseIf Subfolders And ((list(i).Info.Attributes And FILE_ATTRIBUTE_REPARSE_POINT) = 0) Then
      p = JoinPath(Path, list(i).Name)
      If SameFile(p, m_Root) = False Then CountFolder p, True, Verify, HasLinks
      If RunStop Then Exit Sub
    End If
  Next
  Tick False
End Sub

'--- Folders ---

'Lists a folder (without "." and ".."). A failure is asked (Retry, Skip folder, Cancel job).
Private Function ListFolder(Path As String, List() As RN_ENTRY, Count As Long) As Boolean
  Dim e As Long, ans As Long
  Do
    e = ReadFolder(Path, List, Count)
    If e = 0 Then
      ListFolder = True
      Exit Function
    End If
    ans = RunError(COPYERR_LISTFOLDER, Path, 0, e)
    If ans = COPYANSWER_CANCELJOB Then m_Cancelled = True
    If ans <> COPYANSWER_RETRY Then Exit Function
  Loop
End Function

Private Function ListFolderQuiet(Path As String, List() As RN_ENTRY, Count As Long) As Boolean
  ListFolderQuiet = (ReadFolder(Path, List, Count) = 0)
End Function

'Returns 0, or the system's error.
Private Function ReadFolder(Path As String, List() As RN_ENTRY, Count As Long) As Long
  Dim h As LongPtr, e As RN_ENTRY
  Count = 0
  ReDim List(0 To 64)
  h = OpenFolder(Path)
  If h = NO_HANDLE Then
    ReadFolder = FileError
    Exit Function
  End If
  Do While NextInFolder(h, e.Name, e.Info)
    Count = (Count + 1)
    If Count > UBound(List) Then ReDim Preserve List(0 To (UBound(List) * 2))
    List(Count) = e
    If (Count And 1023) = 0 Then Tick False
  Loop
  ReadFolder = FileError
  CloseFolder h
End Function

'Creates a target folder (it may exist). A failure is asked (Retry, Skip, Cancel job).
Private Function MakeFolder(Path As String, Optional ByVal Mode As Long = 0) As Boolean
  Dim ans As Long
  Do
    If MakeOneFolder(Path, Mode) Then
      If m_Src.DeleteSource Then FolderToDisk FolderAbove(Path)
      MakeFolder = True
      Exit Function
    End If
    ans = RunError(COPYERR_CREATEFOLDER, Path, 0, FileError)
    If ans = COPYANSWER_CANCELJOB Then m_Cancelled = True
    If ans <> COPYANSWER_RETRY Then Exit Function
  Loop
End Function

'Creates a folder and every missing folder above it.
Private Function MakeFolderTree(Path As String) As Boolean
  Dim p As String
  If FolderExists(Path) Then
    MakeFolderTree = True
    Exit Function
  End If
  p = FolderAbove(Path)
  If Len(p) > 0 Then
    If MakeFolderTree(p) = False Then Exit Function
  End If
  MakeFolderTree = MakeFolder(Path)
End Function

Private Sub SetFolderInfo(dst As String, Info As FILE_INFO)
  Dim ans As Long
  Do
    If SetFileTimes(dst, Info, True) Then Exit Do
    ans = RunError(COPYERR_TIMESTAMPS, dst, 0, FileError)
    If ans = COPYANSWER_CANCELJOB Then
      m_Cancelled = True
      Exit Sub
    End If
    If ans <> COPYANSWER_RETRY Then Exit Do   'Ignore: on to the attributes
  Loop
  Do
    If CopyAttributes(dst, Info, m_Src.ResetAttributes) Then Exit Do
    ans = RunError(COPYERR_ATTRIBUTES, dst, 0, FileError)
    If ans = COPYANSWER_CANCELJOB Then m_Cancelled = True
    If ans <> COPYANSWER_RETRY Then Exit Sub
  Loop
End Sub

'--- Delete source ---

'After a file was copied to dst (r). A source that is not what it was when its copy began (another program writes it) stays.
Private Sub RemoveSource(src As String, dst As String, r As COPY_RESULT)
  Dim cur As FILE_INFO
  If GetFileInfo(src, cur) Then
    If (cur.Size <> r.Size) Or (cur.Written <> r.Written) Then
      NoteError src, "changed while it was copied, not deleted"
      Exit Sub
    End If
  End If
  FolderToDisk FolderAbove(dst)
  If m_LinksOnly Then
    NoteOnlyCopy dst
    AddKey LinkKey(src, True)
  ElseIf DeleteSourceFile(src) Then
    NoteOnlyCopy dst
  End If
End Sub

'Returns True when the file is gone (another program may have deleted it).
Private Function DeleteSourceFile(src As String) As Boolean
  Dim ans As Long
  Do
    ClearReadOnly src
    If RemoveFile(src) Then
      DeleteSourceFile = True
      Exit Function
    End If
    ans = RunError(COPYERR_DELETE, src, 0, FileError)
    If ans = COPYANSWER_CANCELJOB Then m_Cancelled = True
    If ans <> COPYANSWER_RETRY Then
      DeleteSourceFile = (GetAttributes(src) = NO_ATTRIBUTES)
      Exit Function
    End If
  Loop
End Function

Private Sub ClearReadOnly(Path As String)
  Dim a As Long
  If DELETE_NEEDS_WRITABLE = False Then Exit Sub
  a = GetAttributes(Path)
  If a = NO_ATTRIBUTES Then Exit Sub
  If (a And FILE_ATTRIBUTE_READONLY) <> 0 Then Call SetAttributes(Path, (a And (Not FILE_ATTRIBUTE_READONLY)))
End Sub

'Removes a source folder if it is empty now. A folder that still has files (not copied, or errors) stays,
'and that is not a failure.
Private Sub DeleteSourceFolder(src As String)
  Dim e As Long, ans As Long
  If IsLink(src) Then
    WriteLog ("The source is a link to a folder, the link stays: " & src)
    Exit Sub
  End If
  Do
    ClearReadOnly src
    If RemoveOneFolder(src) Then Exit Sub
    e = FileError
    If e = ERR_DIR_NOT_EMPTY Then Exit Sub
    ans = RunError(COPYERR_DELETE, src, 0, e)
    If ans = COPYANSWER_CANCELJOB Then m_Cancelled = True
    If ans <> COPYANSWER_RETRY Then Exit Sub
  Loop
End Sub

'--- Targets that are the only copy ---

'dst now holds a file whose source is gone (a link's: about to be). Kept by name, and by the file's own number: one target folder may
'be written in two ways (a share, a link).
Private Sub NoteOnlyCopy(dst As String)
  Dim s As String
  AddKey TextKey("=" & dst)
  AddKey TextKey("~" & UCase$(dst))
  s = FileId(dst)
  If Len(s) > 0 Then AddKey TextKey("#" & s)
End Sub

'True if the existing target dst is such a file. A name that differs only in case is the same file on some file systems (FAT on
'Linux too): then it is there with yet another case as well. That is tried with the letters A to Z, which every such file system
'takes as the same. (FAT on Linux has no lasting file numbers, so FileId alone is not enough.)
Private Function OnlyCopy(dst As String) As Boolean
  Dim i As Long, k As Long, p As String, s As String
  If m_KeyCount = 0 Then Exit Function
  s = FileId(dst)
  If HasKey(TextKey("=" & dst)) Then
    OnlyCopy = True
  ElseIf (Len(s) > 0) And HasKey(TextKey("#" & s)) Then
    OnlyCopy = True
  ElseIf HasKey(TextKey("~" & UCase$(dst))) Then
    k = Len(dst)
    Do
      i = InStrRev(dst, PATH_SEP, k)
      If i = 0 Then Exit Function
      s = Mid$(dst, (i + 1), (k - i))
      p = OtherCase(s)
      If p <> s Then Exit Do
      k = (i - 1)
      If k < 1 Then Exit Function
    Loop
    OnlyCopy = SameFile(dst, (Left$(dst, i) & p & Mid$(dst, (k + 1))))
  End If
End Function

'The letters A to Z in the other case.
Private Function OtherCase(Text As String) As String
  Dim i As Long, c As Long, s As String
  s = Text
  For i = 1 To Len(s)
    c = AscW(Mid$(s, i, 1))
    If ((c >= 65) And (c <= 90)) Or ((c >= 97) And (c <= 122)) Then Mid$(s, i, 1) = ChrW$(c Xor 32)
  Next
  OtherCase = s
End Function

'A link of this source that CopyLinks has been at; Copied: it was copied.
Private Function LinkKey(Path As String, ByVal Copied As Boolean) As LongLong
  If LINKS_ARE_FILES Then LinkKey = TextKey(IIf(Copied, "+", "*") & m_SrcNr & Path)
End Function

'A fingerprint of a text, 62 bits, never 0.
Private Function TextKey(Text As String) As LongLong
  Dim a As LongLong, b As LongLong, c As Long, i As Long
  a = 1
  b = 7
  For i = 1 To Len(Text)
    c = (AscW(Mid$(Text, i, 1)) And &HFFFF&)
    a = (((a * 65599) + c) Mod KEY_PRIME1)
    b = (((b * 131071) + c) Mod KEY_PRIME2)
  Next
  TextKey = (((a * 2147483648^) + b) + 1)
End Function

'Where Key is in m_Keys, or the free place for it.
Private Function KeyPlace(ByVal Key As LongLong) As Long
  Dim n As Long, i As Long
  n = (UBound(m_Keys) + 1)
  i = CLng(Key Mod n)
  Do While (m_Keys(i) <> 0) And (m_Keys(i) <> Key)
    i = (i + 1)
    If i = n Then i = 0
  Loop
  KeyPlace = i
End Function

Private Function HasKey(ByVal Key As LongLong) As Boolean
  If (Key <> 0) And (m_KeyCount > 0) Then HasKey = (m_Keys(KeyPlace(Key)) = Key)
End Function

Private Sub AddKey(ByVal Key As LongLong)
  Dim i As Long, old() As LongLong
  If Key = 0 Then Exit Sub
  If (m_KeyCount * 2) > UBound(m_Keys) Then
    old = m_Keys
    ReDim m_Keys(0 To (((UBound(old) + 1) * 2) - 1))
    For i = 0 To UBound(old)
      If old(i) <> 0 Then m_Keys(KeyPlace(old(i))) = old(i)
    Next
  End If
  i = KeyPlace(Key)
  If m_Keys(i) <> Key Then
    m_Keys(i) = Key
    m_KeyCount = (m_KeyCount + 1)
  End If
End Sub

'--- The client's calls ---

'A failure (or an existing target): counted, logged once, and answered: automatically with "ignore errors" (the source's option
'or RunIgnoreAll), else by the user.
Public Function RunError(ByVal Kind As Long, Path As String, ByVal Offset As Currency, ByVal WinError As Long) As Long
  Dim a As Long
  'An existing target is a question, not a failure: it is logged but not counted.
  If Kind <> COPYERR_TARGETEXISTS Then
    RunErrors = (RunErrors + 1)
    RunLastError = (Path & ": " & KindShortName(Kind) & IIf(Offset > 0, " at byte " & Format$(CDbl(Offset) * 10000#, "#,##0"), ""))
  End If
  If (Kind >= 1) And (Kind <= RUN_KINDS) Then a = m_KindAnswer(Kind)
  If a <> 0 Then
    'The error dialog's "all errors of this kind" (T2.3).
  ElseIf (m_AllAnswer <> 0) And (Kind <> COPYERR_TARGETEXISTS) And ((CopyAnswersFor(Kind) And AnswerBit(m_AllAnswer)) <> 0) Then
    'The error dialog's "all errors": only the errors that have that answer; the others still ask (owner,
    '2026-12-07). An existing target is a question, not an error: it has its own box.
    a = m_AllAnswer
  ElseIf m_Src.IgnoreErrors Or RunIgnoreAll Then
    Select Case Kind
      Case COPYERR_READ, COPYERR_TIMESTAMPS, COPYERR_ATTRIBUTES, COPYERR_DELETE, COPYERR_VERIFY
        a = COPYANSWER_IGNORE
      Case Else
        a = COPYANSWER_SKIPFILE
    End Select
  Else
    a = frmWorker.AskUser(Kind, Path, Offset, WinError, CopyAnswersFor(Kind))
  End If
  WriteLog (KindText(Kind) & ": " & Path & IIf(Offset > 0, " (at byte " & Bytes(Offset) & ")", "") & IIf(WinError <> 0, ": error " & WinError & ", " & ErrorText(WinError), "") & " -> " & AnswerText(a))
  RunError = a
End Function

'The error dialog's "all errors of this kind" (or "every existing file"): Answer from now on, without asking.
Public Sub SetKindAnswer(ByVal Kind As Long, ByVal Answer As Long)
  If (Kind >= 1) And (Kind <= RUN_KINDS) Then m_KindAnswer(Kind) = Answer
End Sub

'The error dialog's "all errors": Answer from now on for every error that has it, without asking.
Public Sub SetAllAnswer(ByVal Answer As Long)
  m_AllAnswer = Answer
End Sub

'Forgets the answers the error dialog's check boxes gave: every error is asked about again (the copy
'window's "Ignore all errors" turned off, and the start of a job).
Public Sub RunClearAnswers()
  Dim i As Long
  For i = 1 To RUN_KINDS
    m_KindAnswer(i) = 0
  Next
  m_AllAnswer = 0
End Sub

'Progress of the current file. Returns False to stop.
Public Function RunProgress(ByVal Done As Currency) As Boolean
  RunBytesDone = (m_BytesBase + Done)
  RunCurrentDone = Done
  Tick False
  RunProgress = ((RunStop = False) And (m_Cancelled = False))
End Function

'Progress of the verify after copy (T6.3): Done bytes of the current file are read back and compared. The
'total counts the file's copy and then its verify. Returns False to stop.
Public Function RunVerifyProgress(ByVal Done As Currency) As Boolean
  RunBytesDone = (m_BytesBase + RunCurrentSize + Done)
  RunVerifyDone = Done
  Tick False
  RunVerifyProgress = ((RunStop = False) And (m_Cancelled = False))
End Function

'Lets the window work (its timer shows the progress and takes commands), at most every TICK_MS. While
'the window's Pause is on, the job waits here, between two blocks (the current files stay open, shared).
Private Sub Tick(ByVal Always As Boolean)
  Dim t As Long
  t = TickCount()
  If (Always = False) And (Abs(t - m_LastTick) < TICK_MS) And (RunPause = False) Then Exit Sub
  m_LastTick = t
  DoEvents
  Do While RunPause And (RunStop = False) And (m_Cancelled = False)
    Sleep 50
    DoEvents
  Loop
End Sub

'--- Texts and the log ---

Public Function KindText(ByVal Kind As Long) As String
  Select Case Kind
    Case COPYERR_OPENSOURCE: KindText = "Can't open the source"
    Case COPYERR_READ: KindText = "Read error"
    Case COPYERR_CREATETARGET: KindText = "Can't create the target"
    Case COPYERR_WRITE: KindText = "Write error"
    Case COPYERR_TIMESTAMPS: KindText = "Can't set the timestamps"
    Case COPYERR_ATTRIBUTES: KindText = "Can't set the attributes"
    Case COPYERR_TARGETEXISTS: KindText = "The target exists"
    Case COPYERR_DELETE: KindText = "Can't delete the source"
    Case COPYERR_LISTFOLDER: KindText = "Can't list the folder"
    Case COPYERR_CREATEFOLDER: KindText = "Can't create the folder"
    Case COPYERR_VERIFY: KindText = "The copy differs from the source"
    Case Else: KindText = ("Error " & Kind)
  End Select
End Function

Public Function AnswerText(ByVal Answer As Long) As String
  Select Case Answer
    Case COPYANSWER_RETRY: AnswerText = "retried"
    Case COPYANSWER_IGNORE: AnswerText = "ignored"
    Case COPYANSWER_SKIPFILE: AnswerText = "skipped"
    Case COPYANSWER_CANCELJOB: AnswerText = "job cancelled"
    Case COPYANSWER_OVERWRITE: AnswerText = "overwritten"
  End Select
End Function

'A raw Currency as a whole number of bytes.
Public Function Bytes(ByVal Raw As Currency) As String
  Bytes = CStr(Raw * 10000@)
End Function

'One line in the job's error log, when the job has one (owner, 2026-12-07: optional, one file per job that
'the user picks: JobLogErrors, JobErrorLog). Added to the end; Unicode, made when needed.
Private Sub WriteLog(Text As String)
  If (JobLogErrors = False) Or (Len(JobErrorLog) = 0) Then Exit Sub
  If AppendLine(JobErrorLog, (Format$(Now, "yyyy-mm-dd hh:nn:ss") & "  " & JobName & "  " & Text)) Then RunLogFile = JobErrorLog
End Sub

'The short names of the failure kinds (the error dialog's title and check boxes, the job list).
Public Function KindShortName(ByVal Kind As Long) As String
  Select Case Kind
    Case COPYERR_TARGETEXISTS: KindShortName = "file exists"
    Case Else: KindShortName = (KindNoun(Kind) & " error")
  End Select
End Function

Public Function KindNoun(ByVal Kind As Long) As String
  Select Case Kind
    Case COPYERR_OPENSOURCE: KindNoun = "open"
    Case COPYERR_READ: KindNoun = "read"
    Case COPYERR_CREATETARGET: KindNoun = "create"
    Case COPYERR_WRITE: KindNoun = "write"
    Case COPYERR_TIMESTAMPS: KindNoun = "timestamp"
    Case COPYERR_ATTRIBUTES: KindNoun = "attribute"
    Case COPYERR_DELETE: KindNoun = "delete"
    Case COPYERR_LISTFOLDER: KindNoun = "folder read"
    Case COPYERR_CREATEFOLDER: KindNoun = "folder create"
    Case COPYERR_VERIFY: KindNoun = "verify"
    Case Else: KindNoun = "other"
  End Select
End Function
