Attribute VB_Name = "modJob"
Option Explicit

'A copy job (D1, D4) and its plain text form: the job file the main window hands to a worker (D10), and
'the format T3.3 saves. Unicode text, one "Key=Value" per line; keys are not case-sensitive and unknown
'keys are ignored. Job keys come first; each Source= starts a source, and the option keys after it belong
'to that source (as in v2, the target and options are per source):
'
'  Name=Backup                  the job's name
'  ResultFile=C:\...\x.txt      optional: the worker writes its result there when the job ends
'  ExitWhenDone=1               optional: the worker's window closes when the job ends
'  Source=C:\Users\Me\Pictures  a folder or a file
'  Target=E:\Backup             the folder it is copied into: E:\Backup\Pictures (a drive root D:\ as
'                               E:\Backup\D, as v2)
'  Subfolders=1  Overwrite=0  OnlyNewer=0  ResetAttributes=0  IgnoreErrors=0  DeleteSource=0
'  DeleteAfterErrors=0  Verify=0  the options (D4, T6.3), 1 = on; defaults as shown (Subfolders on, the
'                               rest off)
'  StartHidden=1                optional, saved jobs only: the job starts hidden (D11)
'  LogErrors=1                  optional: every error (ignored ones too) goes into ErrorLog (owner,
'  ErrorLog=D:\Logs\x.log       2026-12-07: optional, one file per job that the user picks); the file
'                               is kept when LogErrors is off
'
'The saved jobs (T3.3) are one file of these, %APPDATA%\Ubehage's EasyCopy-64bit\Jobs.txt: each Name= starts
'a job. Lines without a known key (such as the "; ..." note at the top) are ignored, so the file may be
'edited by hand. It is written as Unicode; read as Unicode, UTF-8 or ANSI (ReadTextFile).

Private Const JOBS_FOLDER As String = "Ubehage's EasyCopy-64bit"
Private Const JOBS_FILE As String = "Jobs.txt"
Private Const JOBS_DRAFT As String = "Jobs.draft.txt"

Public Type JOB_SOURCE
  Path As String
  Target As String
  Subfolders As Boolean
  Overwrite As Boolean          'overwrite an existing target without asking
  OnlyNewer As Boolean          'copy only files missing in the target or newer than the target's
  ResetAttributes As Boolean    'targets get plain attributes
  IgnoreErrors As Boolean       'every failure is answered automatically (never Retry), nothing waits
  DeleteSource As Boolean       'delete each source file once it is copied, and emptied source folders
  DeleteAfterErrors As Boolean  'also delete source files that were cut off by a read error
  Verify As Boolean             'read each copy back and compare it with checksums taken while copying (T6.3)
End Type

Global JobName As String
Global JobResultFile As String
Global JobExitWhenDone As Boolean
Global JobStartHidden As Boolean
Global JobLogErrors As Boolean  'errors (ignored ones too) are written to JobErrorLog (owner: optional)
Global JobErrorLog As String
Global JobSources() As JOB_SOURCE   '1 to JobSourceCount
Global JobSourceCount As Long

Public Sub ParseJob(Text As String)
  Dim l() As String, i As Long, s As String, p As Long, k As String, v As String, b As Boolean
  JobName = "Job"
  JobResultFile = ""
  JobExitWhenDone = False
  JobStartHidden = False
  JobLogErrors = False
  JobErrorLog = ""
  JobSourceCount = 0
  ReDim JobSources(0 To 0)
  l = Split(Replace$(Text, vbCr, ""), vbLf)
  For i = 0 To UBound(l)
    s = l(i)
    If Left$(s, 1) = ChrW$(&HFEFF) Then s = Mid$(s, 2)
    p = InStr(s, "=")
    If p > 1 Then
      k = LCase$(Trim$(Left$(s, (p - 1))))
      v = Mid$(s, (p + 1))
      b = (Val(v) <> 0)
      Select Case k
        Case "name": JobName = v
        Case "resultfile": JobResultFile = v
        Case "exitwhendone": JobExitWhenDone = b
        Case "starthidden": JobStartHidden = b
        Case "logerrors": JobLogErrors = b
        Case "errorlog": JobErrorLog = v
        Case "source"
          JobSourceCount = (JobSourceCount + 1)
          ReDim Preserve JobSources(0 To JobSourceCount)
          With JobSources(JobSourceCount)
            .Path = v
            .Subfolders = True
          End With
        Case Else
          If JobSourceCount > 0 Then
            With JobSources(JobSourceCount)
              Select Case k
                Case "target": .Target = v
                Case "subfolders": .Subfolders = b
                Case "overwrite": .Overwrite = b
                Case "onlynewer": .OnlyNewer = b
                Case "resetattributes": .ResetAttributes = b
                Case "ignoreerrors": .IgnoreErrors = b
                Case "deletesource": .DeleteSource = b
                Case "deleteaftererrors": .DeleteAfterErrors = b
                Case "verify": .Verify = b
              End Select
            End With
          End If
      End Select
    End If
  Next
End Sub

'The job as text (for the job file and for the saved jobs). One piece per source, joined at the end: adding
'each source to one long string copies that string again every time, which made a job of thousands of
'sources freeze the main window (it compares the jobs' texts four times a second; T4.2).
Public Function JobText() As String
  Dim t As String, i As Long, p() As String
  ReDim p(0 To JobSourceCount)
  t = ("Name=" & JobName & vbCrLf)
  If Len(JobResultFile) > 0 Then t = (t & "ResultFile=" & JobResultFile & vbCrLf)
  If JobExitWhenDone Then t = (t & "ExitWhenDone=1" & vbCrLf)
  If JobStartHidden Then t = (t & "StartHidden=1" & vbCrLf)
  If JobLogErrors Then t = (t & "LogErrors=1" & vbCrLf)
  If Len(JobErrorLog) > 0 Then t = (t & "ErrorLog=" & JobErrorLog & vbCrLf)
  p(0) = t
  For i = 1 To JobSourceCount
    With JobSources(i)
      p(i) = ("Source=" & .Path & vbCrLf & "Target=" & .Target & vbCrLf & _
        "Subfolders=" & Flag(.Subfolders) & vbCrLf & "Overwrite=" & Flag(.Overwrite) & vbCrLf & "OnlyNewer=" & Flag(.OnlyNewer) & vbCrLf & _
        "ResetAttributes=" & Flag(.ResetAttributes) & vbCrLf & "IgnoreErrors=" & Flag(.IgnoreErrors) & vbCrLf & _
        "DeleteSource=" & Flag(.DeleteSource) & vbCrLf & "DeleteAfterErrors=" & Flag(.DeleteAfterErrors) & vbCrLf & "Verify=" & Flag(.Verify) & vbCrLf)
    End With
  Next
  JobText = Join(p, "")
End Function

'Splits the saved jobs into one text per job for ParseJob: a line "Name=..." starts the next job. Lines
'before the first Name= belong to the first job. Returns the number of jobs (Jobs is 1 to that). Each job's
'lines are joined once (as JobText: not added one by one to a growing string).
Public Function SplitJobs(Text As String, Jobs() As String) As Long
  Dim l() As String, i As Long, n As Long, s As String, first() As Long, j As Long, last As Long, part() As String
  ReDim Jobs(0 To 0)
  ReDim first(0 To 0)
  l = Split(Replace$(Text, vbCr, ""), vbLf)
  For i = 0 To UBound(l)
    s = l(i)
    If Left$(s, 1) = ChrW$(&HFEFF) Then
      s = Mid$(s, 2)
      l(i) = s
    End If
    If LCase$(Left$(LTrim$(s), 5)) = "name=" Then
      n = (n + 1)
      ReDim Preserve first(0 To n)
      first(n) = i
    End If
  Next
  If n = 0 Then Exit Function
  first(1) = 0
  ReDim Jobs(0 To n)
  For j = 1 To n
    If j < n Then last = (first(j + 1) - 1) Else last = UBound(l)
    'One more, empty, piece: every line ends with vbCrLf, the last one too.
    ReDim part(0 To ((last - first(j)) + 1))
    For i = first(j) To last
      part(i - first(j)) = l(i)
    Next
    Jobs(j) = Join(part, vbCrLf)
  Next
  SplitJobs = n
End Function

'The saved jobs' file. Folder: also makes the folder when it is missing.
Public Function JobsFilePath(Optional ByVal MakeFolder As Boolean = False) As String
  Dim s As String
  s = SettingsFolder()
  If Len(s) = 0 Then Exit Function
  s = JoinPath(s, JOBS_FOLDER)
  If MakeFolder Then Call MakeOneFolder(s)
  JobsFilePath = JoinPath(s, JOBS_FILE)
End Function

'The draft beside the jobs file (owner, 2026-12-07): when the PC is shut down (by "Shut down at end" or by
'Windows) while the main window has unsaved job changes, they are kept there and loaded at the next start
'as unsaved changes. Same format, plus "DraftBase=" (before the first job: which saved jobs it was based
'on) and "DraftOf=" in each job (the saved job it came from, 0 = new); ParseJob ignores both.
Public Function DraftFilePath(Optional ByVal MakeFolder As Boolean = False) As String
  Dim f As String
  f = JobsFilePath(MakeFolder)
  If Len(f) = 0 Then Exit Function
  DraftFilePath = (Left$(f, (Len(f) - Len(JOBS_FILE))) & JOBS_DRAFT)
End Function

Public Sub DeleteDraftFile()
  Dim f As String
  f = DraftFilePath()
  If Len(f) > 0 Then Call DeleteUnicodeFile(f)
End Sub

'The value of Key in a job's text (or the text before the first job), "" when it has none.
Public Function JobKeyValue(Text As String, Key As String) As String
  Dim l() As String, i As Long, s As String, p As Long
  l = Split(Replace$(Text, vbCr, ""), vbLf)
  For i = 0 To UBound(l)
    s = l(i)
    p = InStr(s, "=")
    If p > 1 Then
      If LCase$(Trim$(Left$(s, (p - 1)))) = LCase$(Key) Then
        JobKeyValue = Mid$(s, (p + 1))
        Exit Function
      End If
    End If
  Next
End Function

'A short fingerprint of a text (for DraftBase=): its length and a running sum of its characters.
Public Function TextPrint(Text As String) As String
  Dim i As Long, h As Double
  For i = 1 To Len(Text)
    h = ((h * 31#) + AscW(Mid$(Text, i, 1)) + 65536#)
    h = (h - (Int(h / 2147483647#) * 2147483647#))
  Next
  TextPrint = (Len(Text) & "-" & CLng(h))
End Function

'Writes the saved jobs (or, ToDraft, the draft): first to a temporary file beside it, then put in its
'place, so a crash or a full disk never leaves a half-written file.
Public Function SaveJobsFile(Text As String, Optional ByVal ToDraft As Boolean = False) As Boolean
  Dim f As String, t As String
  If ToDraft Then f = DraftFilePath(True) Else f = JobsFilePath(True)
  If Len(f) = 0 Then Exit Function
  t = (f & ".new")
  If WriteUnicodeFile(t, Text) = False Then
    Call DeleteUnicodeFile(t)
    Exit Function
  End If
  If RenameFile(t, f, True, True) = False Then
    Call DeleteUnicodeFile(t)
    Exit Function
  End If
  SaveJobsFile = True
End Function

Private Function Flag(ByVal Value As Boolean) As String
  If Value Then Flag = "1" Else Flag = "0"
End Function
