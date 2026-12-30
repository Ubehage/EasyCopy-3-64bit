Attribute VB_Name = "modCopy"
Option Explicit

'The copy engine, one file at a time (T2.1). The system's calls are in modFileWindows.bas / modFileLinux.bas
'(with modFile.bas); besides those it needs only ICopyClient.cls.
'
'  - Small files (under 1 MB) go through CopyWithSystem (Windows: CopyFileExW, which T0.4 measured 7-8 times
'    faster than own reads and writes for them). If it fails for any reason, the file goes to the own engine, which reads it
'    again and reports the failure as its own (cheap for a small file).
'  - Big files: the own engine, 4 MB blocks, unbuffered (with an aligned buffer) where the
'    drive allows it, else buffered. The last block of an unbuffered
'    target is written padded to whole sectors and the file then cut to its exact size.
'  - The source is only ever opened for reading and shared for everything (read, write, delete), with
'    OPEN_EXISTING: nothing on it is created, changed or locked.
'  - Unicode names, long paths, 64-bit sizes and offsets.
'  - Every failure goes to the client (ICopyClient.CopyError) with its kind, path, offset and system error,
'    and the engine does what it answers. It never retries on its own, so it can't loop on a failing spot.
'  - An ignored read error (D8) cuts the file off at the failing point: the failed 4 MB block is read again
'    in 4 KB pieces up to the first piece that fails, so everything before the bad spot is saved at the
'    cost of one more failing read. The rest of the file is not read. A cut file keeps the time it was
'    written (not the source's), so it never looks complete.
'  - When the data is done: the source's timestamps (created, accessed, written) and attributes (read-only,
'    hidden, system, archive, not indexed), or plain attributes with ResetAttributes (as v2).
'  - An existing target is never emptied before the copy has succeeded (T5.1): the copy goes to a temporary
'    file beside it, which takes its place only when the copy is done (CopyOneFile, ReplaceTarget).
'  - Retry works after a drive was unplugged and plugged in again (T5.2): the file is opened again (CopyOwn).
'  - Verify after copy (T6.3, optional): a CRC-32 of each piece of the source is taken while it is copied, so
'    the source is still read once; the copy is then read back from the disk and compared piece by piece
'    (CheckCopy, VerifyCopy). The pieces' results are the map the copy window shows (CopyMapState).
'
'Sizes and offsets are "raw" Currency: the Currency's 64-bit integer is the number of bytes (value =
'bytes / 10000).

Public Const COPYERR_OPENSOURCE As Long = 1    'the source can't be opened or read at all
Public Const COPYERR_READ As Long = 2          'a read failed (Offset: where the failed block starts)
Public Const COPYERR_CREATETARGET As Long = 3  'the target can't be created
Public Const COPYERR_WRITE As Long = 4         'a write failed (disk full, drive gone, ...)
Public Const COPYERR_TIMESTAMPS As Long = 5    'the timestamps could not be set
Public Const COPYERR_ATTRIBUTES As Long = 6    'the attributes could not be set
'Kinds of the job runner (modRun, T2.2), asked through CopyAsk:
Public Const COPYERR_TARGETEXISTS As Long = 7  'the target exists and Overwrite is off (WinError 0)
Public Const COPYERR_DELETE As Long = 8        'a source file or folder could not be deleted ("delete source")
Public Const COPYERR_LISTFOLDER As Long = 9    'a source folder could not be listed
Public Const COPYERR_CREATEFOLDER As Long = 10 'a target folder could not be created
'Verify after copy (T6.3):
Public Const COPYERR_VERIFY As Long = 11       'the copy differs from the source, or could not be read back (Offset: the first bad piece)

Public Const COPYANSWER_RETRY As Long = 1
Public Const COPYANSWER_IGNORE As Long = 2     'read: cut the file off here (D8); timestamps/attributes: go on
Public Const COPYANSWER_SKIPFILE As Long = 3   'the file is not copied; a part already written is removed
Public Const COPYANSWER_CANCELJOB As Long = 4  'as Skip file, and the job ends
Public Const COPYANSWER_OVERWRITE As Long = 5  'only for COPYERR_TARGETEXISTS

Public Const COPYRESULT_DONE As Long = 0
Public Const COPYRESULT_CUTOFF As Long = 1     'copied up to a read error, the rest is lost
Public Const COPYRESULT_SKIPPED As Long = 2
Public Const COPYRESULT_CANCELLED As Long = 3  'the client answered Cancel job
Public Const COPYRESULT_STOPPED As Long = 4    'the client's CopyProgress returned False

Public Const COPYMETHOD_SYSTEM As Long = 1     'CopyWithSystem
Public Const COPYMETHOD_OWN As Long = 2

Public Type COPY_RESULT
  Status As Long       'COPYRESULT_*
  Method As Long       'COPYMETHOD_* that wrote the target (0 = none)
  Size As Currency     'the source's size (raw)
  Written As LongLong  'and when it was written, both as the copy began
  Copied As Currency   'bytes in the target (raw)
  Lost As Currency     'bytes of a cut file not copied (raw)
  Errors As Long       'failures reported to the client for this file
  KeptOld As Boolean   'cut off, and the existing target held as many bytes or more: it was kept (T5.1)
  Verified As Boolean  'verify after copy: the copy was read back and is the same as the source (T6.3)
  VerifyFailed As Boolean  'verify after copy: it differs (or could not be read back), and Ignore kept it
End Type

'The map of the verify after copy (T6.3), for the copy window: the file in CopyMapPieces pieces, each 0 = not
'checked yet, 1 = the same as the source, 2 = differs (or could not be read back). CopyMapActive is True while
'a file is being verified.
Global CopyMapActive As Boolean
Global CopyMapPieces As Long
Global CopyMapState() As Byte      '0 to CopyMapPieces - 1

Private Const BLOCK_SIZE As Long = 4194304     '4 MB
Private Const PIECE_SIZE As Long = 4096        'reads after a failed block (D8)
Private Const ALIGN_SIZE As Long = 4096        'unbuffered I/O: offsets and lengths are multiples of this
Private Const SMALL_FILE_RAW As Currency = 104.8576@   '1 MB
Private Const SPARE_RAW As Currency = 104.8576@        'free space kept beyond a temporary file (T5.1): 1 MB
Private Const TEMP_EXT As String = ".EasyCopy64.tmp"    'the temporary file beside an existing target (T5.1)
Private Const MAX_PIECES As Long = 4096        'verify (T6.3): a file has at most this many checksums
Private Const MIN_PIECE As Long = 4096         'and each covers at least this many bytes (a power of two)

Private Const FILE_ATTRIBUTES_SPECIAL As Long = &H7   'read-only, hidden, system: such a file can't be overwritten

Dim m_Buffer As LongPtr              'BLOCK_SIZE bytes from AllocBlock (page-aligned), kept until CopyCleanup
'Verify after copy (T6.3): CRC32 per piece of the source (taken while copying) and of the copy (read back).
Dim m_PieceSize As Double         'bytes per piece, a power of two
Dim m_SrcCrc() As Long            '0 to CopyMapPieces - 1
Dim m_DstCrc() As Long
Dim m_CrcWay As Long              '0 = not decided yet, 1 = SystemCrc, 2 = own table (CrcOwn)
Dim m_CrcTable(0 To 255) As Long
Dim m_CrcBytes() As Byte          'CrcOwn's copy of the data

'--- Public ---

'The answers that make sense for a kind of failure, as bits: 2 ^ COPYANSWER_*.
Public Function CopyAnswersFor(ByVal Kind As Long) As Long
  Select Case Kind
    Case COPYERR_READ, COPYERR_VERIFY
      CopyAnswersFor = (AnswerBit(COPYANSWER_RETRY) Or AnswerBit(COPYANSWER_IGNORE) Or AnswerBit(COPYANSWER_SKIPFILE) Or AnswerBit(COPYANSWER_CANCELJOB))
    Case COPYERR_TIMESTAMPS, COPYERR_ATTRIBUTES, COPYERR_DELETE
      CopyAnswersFor = (AnswerBit(COPYANSWER_RETRY) Or AnswerBit(COPYANSWER_IGNORE) Or AnswerBit(COPYANSWER_CANCELJOB))
    Case COPYERR_TARGETEXISTS
      CopyAnswersFor = (AnswerBit(COPYANSWER_OVERWRITE) Or AnswerBit(COPYANSWER_SKIPFILE) Or AnswerBit(COPYANSWER_CANCELJOB))
    Case Else
      CopyAnswersFor = (AnswerBit(COPYANSWER_RETRY) Or AnswerBit(COPYANSWER_SKIPFILE) Or AnswerBit(COPYANSWER_CANCELJOB))
  End Select
End Function

Public Function AnswerBit(ByVal Answer As Long) As Long
  AnswerBit = CLng(2 ^ Answer)
End Function

'Copies Source to Target (full paths), overwriting a target that exists. Returns Result.Status.
'An existing target is replaced only when the copy is done (T5.1): the copy is written to a temporary file
'beside it (TempName), which then takes its place (ReplaceTarget). Until then the old target stays as it
'was, also after Skip file, Cancel job, Stop or a crash. A copy cut off by a read error (D8) replaces it
'only if it holds more bytes than the old target, else the old target is kept (Result.KeptOld). If the
'drive has no room for the temporary file beside the old target, the old target is deleted first and the
'copy is written as a new file (DeleteOld, T5.5). A new target is written directly (there is nothing to
'protect).
'Verify (T6.3): every file goes through the own engine, which takes a checksum of each piece of the source as
'it reads it; the finished copy is then read back and compared (CheckCopy), before it replaces an old target.
'The source is still read only once.
'ToDisk: the copy has reached the disk when this returns (its source is deleted next).
Public Function CopyOneFile(Source As String, Target As String, Client As ICopyClient, ByVal ResetAttributes As Boolean, Result As COPY_RESULT, Optional ByVal Verify As Boolean = False, Optional ByVal ToDisk As Boolean = False) As Long
  Dim tmp As String, info As FILE_INFO, old As FILE_INFO, st As Long, a As Long
  Dim hadOld As Boolean
  Result.Status = COPYRESULT_DONE
  Result.Method = 0
  Result.Size = 0
  Result.Copied = 0
  Result.Lost = 0
  Result.Errors = 0
  Result.KeptOld = False
  Result.Verified = False
  Result.VerifyFailed = False
  'The source's attributes, times and size, without opening it.
  Do
    If GetFileInfo(Source, info) Then Exit Do
    a = Ask(Client, COPYERR_OPENSOURCE, Source, 0, FileError, Result)
    If a <> COPYANSWER_RETRY Then
      CopyOneFile = EndFile(Result, AnswerStatus(a))
      Exit Function
    End If
  Loop
  Result.Size = info.Size
  Result.Written = info.Written
  tmp = Target
  If GetFileInfo(Target, old) Then
    If (old.Attributes And FILE_ATTRIBUTE_DIRECTORY) = 0 Then
      hadOld = True
      If RoomFor(Target, Result.Size) Then tmp = TempName(Target)
    End If
  End If
  If tmp <> Target Then
    ClearFile tmp      'left by a copy that never ended (the worker was killed)
  ElseIf hadOld Then
    st = DeleteOld(Target, Client, Result)
    If st <> -1 Then
      CopyOneFile = EndFile(Result, st)
      Exit Function
    End If
  Else
    PrepareTarget Target
  End If
  st = -1
  If (Result.Size < SMALL_FILE_RAW) And (Verify = False) Then
    'If it fails, the own engine tries the file, and asks its errors.
    st = CopyWithSystem(Source, tmp, Client, ToDisk)
    If st <> -1 Then Result.Method = COPYMETHOD_SYSTEM
    If st = COPYRESULT_DONE Then Result.Copied = Result.Size
  End If
  Do
    If st = -1 Then
      Result.Lost = 0
      st = CopyOwn(Source, tmp, Target, Client, Result, Verify, info, ToDisk)
    End If
    If Verify And ((st = COPYRESULT_DONE) Or (st = COPYRESULT_CUTOFF)) Then
      'The copy read back; -1: Retry (copy it again).
      st = CheckCopy(tmp, Target, Client, Result, st)
      If st <> -1 Then Exit Do
    Else
      Exit Do
    End If
  Loop
  If tmp <> Target Then
    If (st = COPYRESULT_DONE) Or (st = COPYRESULT_CUTOFF) Then st = ReplaceTarget(tmp, Target, info, old, Client, (st = COPYRESULT_CUTOFF), Result, st, ToDisk)
  End If
  If ((st = COPYRESULT_DONE) Or (st = COPYRESULT_CUTOFF)) And (Result.KeptOld = False) Then st = FinishFile(Target, info, Client, ResetAttributes, (st = COPYRESULT_CUTOFF), Result, st)
  CopyOneFile = EndFile(Result, st)
End Function

'Test programs only: which CRC-32 the verify uses (1 = SystemCrc, 2 = CrcOwn), to check that
'both give the same sums. 0 = decide by itself (the normal case).
Public Sub CopySetCrcWay(ByVal Way As Long)
  m_CrcWay = Way
End Sub

'Frees the copy buffer (when the worker ends).
Public Sub CopyCleanup()
  FreeBlock m_Buffer, BLOCK_SIZE
  m_Buffer = 0
End Sub

'--- The two ways of copying ---

'The own engine. Target is the path shown to the client; dst is the file written (the target, or the temporary
'file of CopyOneFile).
'Retry after a read or write error works also when the drive was unplugged and plugged in again (T5.2): the
'old handle can't be used any more then. The source is opened again (as before: read-only, shared, nothing
'created) and read on from where it stopped. A write handle that no longer works is replaced by a new
'target file, written again from the start: what went through the old handle may never have reached the
'disk. That file is always one of this copy (new, temporary, or an old target already overwritten in place).
'A source that opens after Retry may have been changed meanwhile (on Linux often its permissions, to make it
'readable): its times and attributes are read again.
Private Function CopyOwn(Source As String, dst As String, Target As String, Client As ICopyClient, Result As COPY_RESULT, ByVal Verify As Boolean, Info As FILE_INFO, ByVal ToDisk As Boolean) As Long
  Dim hs As LongPtr, hd As LongPtr, srcRaw As Boolean, dstRaw As Boolean, e As Long, a As Long, st As Long
  Dim done As Currency, got As Long, wlen As Long, cut As Boolean, again As Boolean
  hs = NO_HANDLE
  hd = NO_HANDLE
  If m_Buffer = 0 Then m_Buffer = AllocBlock(BLOCK_SIZE)
  If m_Buffer = 0 Then
    a = Ask(Client, COPYERR_READ, Source, 0, ERR_NO_MEMORY, Result)
    If a = COPYANSWER_CANCELJOB Then CopyOwn = COPYRESULT_CANCELLED Else CopyOwn = COPYRESULT_SKIPPED
    Exit Function
  End If
  srcRaw = CanUnbuffer(Source)
  dstRaw = CanUnbuffer(Target)
  If Verify Then StartPieces Result.Size
  Do
    hs = OpenToRead(Source, srcRaw)
    If hs <> NO_HANDLE Then
      If a = COPYANSWER_RETRY Then Call GetFileInfo(Source, Info)
      Exit Do
    End If
    a = Ask(Client, COPYERR_OPENSOURCE, Source, 0, FileError, Result)
    If a <> COPYANSWER_RETRY Then
      CopyOwn = AnswerStatus(a)
      Exit Function
    End If
  Loop
  Do
    hd = OpenToWrite(dst, dstRaw)
    If hd <> NO_HANDLE Then Exit Do
    a = Ask(Client, COPYERR_CREATETARGET, Target, 0, FileError, Result)
    If a <> COPYANSWER_RETRY Then
      CloseFile hs
      CopyOwn = AnswerStatus(a)
      Exit Function
    End If
  Loop
  Result.Method = COPYMETHOD_OWN
  st = COPYRESULT_DONE

FromStart:
  done = 0
  Do
    'Read a block.
    cut = False
    Do
      got = 0
      If hs <> NO_HANDLE Then
        If ReadAt(hs, done, m_Buffer, BLOCK_SIZE, got) Then Exit Do
        e = FileError
      End If
      a = Ask(Client, COPYERR_READ, Source, done, e, Result)
      If a = COPYANSWER_IGNORE Then
        If hs <> NO_HANDLE Then
          got = ReadPieces(hs, done, cut)
        Else
          cut = True
        End If
        Exit Do
      ElseIf a <> COPYANSWER_RETRY Then
        st = AnswerStatus(a)
        GoTo Abort
      End If
      'Retry: the source again, through a new handle (T5.2). If it can't be opened (the drive is not back
      'yet), that error is the next one asked about.
      CloseFile hs
      hs = OpenToRead(Source, srcRaw)
      e = FileError
    Loop
    'Write it.
    again = False
    If got > 0 Then
      wlen = got
      If dstRaw Then wlen = (((got + (ALIGN_SIZE - 1)) \ ALIGN_SIZE) * ALIGN_SIZE)
      Do
        If hd <> NO_HANDLE Then
          If WriteAt(hd, done, m_Buffer, wlen) Then Exit Do
          e = FileError
        End If
        a = Ask(Client, COPYERR_WRITE, Target, done, e, Result)
        If a <> COPYANSWER_RETRY Then
          st = AnswerStatus(a)
          GoTo Abort
        End If
        'Retry: on the same handle while it works (a full disk that has room now); else a new target file,
        'written from the start (T5.2).
        If HandleWorks(hd, dst) = False Then
          CloseFile hd
          hd = OpenToWrite(dst, dstRaw)
          e = FileError
          If hd <> NO_HANDLE Then
            again = True
            Exit Do
          End If
        End If
      Loop
      If again = False Then
        If Verify Then AddCrc m_SrcCrc, done, got
        done = (done + (CCur(got) / 10000@))
      End If
    End If
    If again Then
      done = 0
      If Verify Then StartPieces Result.Size
    Else
      If cut Then
        st = COPYRESULT_CUTOFF
        Exit Do
      End If
      If Client.CopyProgress(done) = False Then
        st = COPYRESULT_STOPPED
        GoTo Abort
      End If
      If got < BLOCK_SIZE Then Exit Do     'the end of the file
    End If
  Loop
  'An unbuffered target was written in whole sectors: cut it to the exact size.
  If dstRaw Then
    If SetFileEnd(hd, dst, done) = False Then
      Do
        a = Ask(Client, COPYERR_WRITE, Target, done, FileError, Result)
        If a <> COPYANSWER_RETRY Then
          st = AnswerStatus(a)
          GoTo Abort
        End If
        If SetFileEnd(hd, dst, done) Then Exit Do
      Loop
    End If
  End If
  'What the system still holds back must reach the disk. If it can't, what was lost is not known: Retry writes the file
  'again from the start.
  If EndWriting(hd, ToDisk) = False Then
    a = Ask(Client, COPYERR_WRITE, Target, 0, FileError, Result)
    If a <> COPYANSWER_RETRY Then
      st = AnswerStatus(a)
      GoTo Abort
    End If
    CloseFile hd
    Do
      hd = OpenToWrite(dst, dstRaw)
      If hd <> NO_HANDLE Then Exit Do
      a = Ask(Client, COPYERR_CREATETARGET, Target, 0, FileError, Result)
      If a <> COPYANSWER_RETRY Then
        st = AnswerStatus(a)
        GoTo Abort
      End If
    Loop
    If Verify Then StartPieces Result.Size
    st = COPYRESULT_DONE
    If hs = NO_HANDLE Then
      hs = OpenToRead(Source, srcRaw)
      e = FileError
    End If
    GoTo FromStart
  End If
  CloseFile hs
  CloseFile hd
  Result.Copied = done
  If st = COPYRESULT_CUTOFF Then
    If Result.Size > done Then Result.Lost = (Result.Size - done)
  End If
  CopyOwn = st
  Exit Function

Abort:
  CloseFile hs
  CloseFile hd
  Call RemoveFile(dst)
  Result.Copied = 0
  CopyOwn = st
End Function

'After a block failed and the client answered Ignore (D8): reads the block at Offset again in 4 KB pieces
'into the buffer, up to the first piece that fails (Cut = True) or the end of the file. Returns the bytes
'read. If every piece reads, the failure is gone and the copy goes on (Cut = False).
Private Function ReadPieces(ByVal h As LongPtr, ByVal Offset As Currency, Cut As Boolean) As Long
  Dim p As Long, g As Long
  Cut = False
  For p = 0 To (BLOCK_SIZE - PIECE_SIZE) Step PIECE_SIZE
    g = 0
    If ReadAt(h, (Offset + (CCur(p) / 10000@)), (m_Buffer + p), PIECE_SIZE, g) = False Then
      Cut = True
      ReadPieces = p
      Exit Function
    End If
    If g < PIECE_SIZE Then
      ReadPieces = (p + g)
      Exit Function
    End If
  Next
  ReadPieces = BLOCK_SIZE
End Function

'--- Verify after copy (T6.3) ---

'Splits a file of Size (raw) into pieces for the checksums: at least MIN_PIECE bytes each, a power of two, at
'most MAX_PIECES of them. The map shows nothing checked yet.
Private Sub StartPieces(ByVal Size As Currency)
  Dim b As Double, n As Long
  b = CDbl(Size * 10000@)
  m_PieceSize = MIN_PIECE
  Do While (b / m_PieceSize) > MAX_PIECES
    m_PieceSize = (m_PieceSize * 2#)
  Loop
  n = CLng(Int((b + (m_PieceSize - 1#)) / m_PieceSize))
  CopyMapActive = False
  CopyMapPieces = n
  If n < 1 Then n = 1
  ReDim m_SrcCrc(0 To (n - 1))
  ReDim m_DstCrc(0 To (n - 1))
  ReDim CopyMapState(0 To (n - 1))
End Sub

'Adds Length bytes of the buffer (data of the file from Offset, raw) to the checksums of their pieces. Bytes
'beyond the pieces (a source that grew while it was copied) have none. A raw Currency becomes bytes as
'CDbl(x * 10000@), which is exact; CDbl(x) * 10000# is not (12 MB became 12582911.999...).
Private Sub AddCrc(Crc() As Long, ByVal Offset As Currency, ByVal Length As Long)
  Dim pos As Double, p As Long, within As Double, n As Long, used As Long
  pos = CDbl(Offset * 10000@)
  Do While used < Length
    p = CLng(Int(pos / m_PieceSize))
    If p >= CopyMapPieces Then Exit Do
    within = (pos - (CDbl(p) * m_PieceSize))
    If (m_PieceSize - within) < CDbl(Length - used) Then n = CLng(m_PieceSize - within) Else n = (Length - used)
    If n < 1 Then Exit Do     'never (positions are whole bytes: Currency * 10000@ is exact); never loop
    Crc(p) = CrcOf(Crc(p), (m_Buffer + used), n)
    used = (used + n)
    pos = (pos + n)
  Loop
End Sub

'CRC-32 (the one of ZIP) of Length bytes at Address, going on from Crc: the system's (SystemCrc) where there
'is one; else the same sum computed here (CrcOwn).
Private Function CrcOf(ByVal Crc As Long, ByVal Address As LongPtr, ByVal Length As Long) As Long
  If m_CrcWay = 0 Then
    If HasSystemCrc() Then m_CrcWay = 1 Else m_CrcWay = 2
  End If
  If m_CrcWay = 1 Then
    CrcOf = SystemCrc(Crc, Address, Length)
  Else
    CrcOf = CrcOwn(Crc, Address, Length)
  End If
End Function

'CRC-32 (polynomial EDB88320, the same result as SystemCrc) without the system.
Private Function CrcOwn(ByVal Crc As Long, ByVal Address As LongPtr, ByVal Length As Long) As Long
  Dim i As Long, j As Long, c As Long
  If m_CrcTable(1) = 0 Then
    For i = 0 To 255
      c = i
      For j = 1 To 8
        If (c And 1) <> 0 Then
          c = (((c And &HFFFFFFFE) \ 2) And &H7FFFFFFF) Xor &HEDB88320
        Else
          c = (((c And &HFFFFFFFE) \ 2) And &H7FFFFFFF)
        End If
      Next
      m_CrcTable(i) = c
    Next
  End If
  If Length <= 0 Then
    CrcOwn = Crc
    Exit Function
  End If
  ReDim m_CrcBytes(0 To (Length - 1))
  CopyFromMemory m_CrcBytes, Address, Length
  c = Not Crc
  For i = 0 To (Length - 1)
    c = ((((c And &HFFFFFF00) \ &H100&) And &HFFFFFF) Xor m_CrcTable((c Xor m_CrcBytes(i)) And &HFF&))
  Next
  CrcOwn = Not c
End Function

'After the copy (Status: done or cut off): reads the written file (dst: the target or its temporary file) back
'and compares it with the source's checksums. The same: Status (Result.Verified). Else the client is asked
'(COPYERR_VERIFY, at the first piece that differs): Retry returns -1 (copy the file again), Ignore keeps the
'copy (Result.VerifyFailed), Skip file and Cancel job remove it. Stop during the verify removes it too.
Private Function CheckCopy(dst As String, Target As String, Client As ICopyClient, Result As COPY_RESULT, ByVal Status As Long) As Long
  Dim r As Long, badAt As Currency, e As Long, a As Long
  r = VerifyCopy(dst, Target, Result.Copied, Client, badAt, e)
  'The map stays on while the question is open; it goes when this file is done with.
  If r = 0 Then
    Result.Verified = True
    CopyMapActive = False
    CheckCopy = Status
    Exit Function
  End If
  If r = 2 Then
    CopyMapActive = False
    ClearFile dst
    Result.Copied = 0
    CheckCopy = COPYRESULT_STOPPED
    Exit Function
  End If
  a = Ask(Client, COPYERR_VERIFY, Target, badAt, e, Result)
  CopyMapActive = False
  Select Case a
    Case COPYANSWER_RETRY
      CheckCopy = -1
    Case COPYANSWER_IGNORE
      Result.VerifyFailed = True
      CheckCopy = Status
    Case Else
      ClearFile dst
      Result.Copied = 0
      CheckCopy = AnswerStatus(a)
  End Select
End Function

'Reads Length bytes (raw) of the written file back (unbuffered where the volume allows it, so they come from
'the disk, not from the cache) and compares each piece's checksum with the source's. Fills CopyMapState as it
'goes and tells the client (VerifyProgress). A block that can't be read counts as different, and the next one
'is read (it never stops at a bad spot). Returns 0 = the same, 1 = differs (BadAt: where the first bad piece
'starts, raw; WinError: the read error, 0 = the data differs), 2 = stopped by the client.
Private Function VerifyCopy(dst As String, Target As String, ByVal Length As Currency, Client As ICopyClient, BadAt As Currency, WinError As Long) As Long
  Dim h As LongPtr, raw As Boolean, total As Double, pos As Double, got As Long, ok As Boolean, n As Long
  Dim p As Long, nextP As Long, lastP As Long, i As Long, bad As Boolean, ends As Double, e As Long
  BadAt = 0
  WinError = 0
  total = CDbl(Length * 10000@)
  If total > (CDbl(CopyMapPieces) * m_PieceSize) Then total = (CDbl(CopyMapPieces) * m_PieceSize)
  'Pieces past the copied length (a cut-off copy) are not checked.
  lastP = (CLng(Int((total + (m_PieceSize - 1#)) / m_PieceSize)) - 1)
  For i = 0 To (CopyMapPieces - 1)
    m_DstCrc(i) = 0
    CopyMapState(i) = 0
  Next
  CopyMapActive = True
  If Client.VerifyProgress(0) = False Then
    VerifyCopy = 2
    GoTo EndVerify
  End If
  If total <= 0 Then GoTo EndVerify
  raw = CanUnbuffer(Target)
  h = OpenToRead(dst, raw)
  If h = NO_HANDLE Then
    WinError = FileError
    For i = 0 To lastP
      CopyMapState(i) = 2
    Next
    VerifyCopy = 1
    GoTo EndVerify
  End If
  nextP = 0
  pos = 0
  Do While pos < total
    got = 0
    ok = ReadAt(h, CCur(pos / 10000#), m_Buffer, BLOCK_SIZE, got)
    If ok = False Then e = FileError
    If (total - pos) < CDbl(BLOCK_SIZE) Then n = CLng(total - pos) Else n = BLOCK_SIZE
    If ok And (got < n) Then
      'Shorter than it was written: the rest of the block is missing.
      e = ERR_PAST_END
      ok = False
    End If
    If ok = False Then
      'This block is bad: every piece it touches differs.
      If WinError = 0 Then WinError = e
      p = CLng(Int(pos / m_PieceSize))
      ends = (pos + n)
      Do While (p <= lastP)
        If (CDbl(p) * m_PieceSize) >= ends Then Exit Do
        CopyMapState(p) = 2
        p = (p + 1)
      Loop
    Else
      AddCrc m_DstCrc, CCur(pos / 10000#), n
    End If
    pos = (pos + n)
    'The pieces that are complete now.
    Do While nextP <= lastP
      ends = ((CDbl(nextP) + 1#) * m_PieceSize)
      If ends > total Then ends = total
      If ends > pos Then Exit Do
      If CopyMapState(nextP) <> 2 Then
        If m_DstCrc(nextP) = m_SrcCrc(nextP) Then CopyMapState(nextP) = 1 Else CopyMapState(nextP) = 2
      End If
      If (CopyMapState(nextP) = 2) And (bad = False) Then
        bad = True
        BadAt = CCur((CDbl(nextP) * m_PieceSize) / 10000#)
      End If
      nextP = (nextP + 1)
    Loop
    If Client.VerifyProgress(CCur(pos / 10000#)) = False Then
      CloseFile h
      VerifyCopy = 2
      GoTo EndVerify
    End If
  Loop
  CloseFile h
  If bad Then VerifyCopy = 1 Else WinError = 0

EndVerify:
End Function

'--- Helpers ---

'Asks the client about a failure and counts it. An answer that does not fit the kind becomes the nearest
'one that does.
Private Function Ask(Client As ICopyClient, ByVal Kind As Long, Path As String, ByVal Offset As Currency, ByVal WinError As Long, Result As COPY_RESULT) As Long
  Result.Errors = (Result.Errors + 1)
  Ask = CopyAsk(Client, Kind, Path, Offset, WinError)
End Function

'Asks the client about a failure (also for the job runner's kinds). An answer that does not fit the kind
'becomes the nearest one that does; an unknown answer is Cancel job.
Public Function CopyAsk(Client As ICopyClient, ByVal Kind As Long, Path As String, ByVal Offset As Currency, ByVal WinError As Long) As Long
  Dim a As Long, allowed As Long
  a = Client.CopyError(Kind, Path, Offset, WinError)
  allowed = CopyAnswersFor(Kind)
  If (a < COPYANSWER_RETRY) Or (a > COPYANSWER_OVERWRITE) Then a = COPYANSWER_CANCELJOB
  If (allowed And AnswerBit(a)) = 0 Then
    If (a = COPYANSWER_IGNORE) And ((allowed And AnswerBit(COPYANSWER_SKIPFILE)) <> 0) Then
      a = COPYANSWER_SKIPFILE
    ElseIf (a = COPYANSWER_SKIPFILE) And ((allowed And AnswerBit(COPYANSWER_IGNORE)) <> 0) Then
      a = COPYANSWER_IGNORE
    Else
      a = COPYANSWER_CANCELJOB
    End If
  End If
  CopyAsk = a
End Function

Private Function AnswerStatus(ByVal Answer As Long) As Long
  If Answer = COPYANSWER_CANCELJOB Then AnswerStatus = COPYRESULT_CANCELLED Else AnswerStatus = COPYRESULT_SKIPPED
End Function

Private Function EndFile(Result As COPY_RESULT, ByVal Status As Long) As Long
  Result.Status = Status
  If (Status <> COPYRESULT_DONE) And (Status <> COPYRESULT_CUTOFF) And (Status <> COPYRESULT_CANCELLED) Then Result.Copied = 0
  EndFile = Status
End Function

'A target that exists and is read-only, hidden or system can't be overwritten: those attributes go first.
Private Sub PrepareTarget(dst As String)
  Dim a As Long
  a = GetAttributes(dst)
  If a = NO_ATTRIBUTES Then Exit Sub
  If (a And FILE_ATTRIBUTES_SPECIAL) <> 0 Then Call SetAttributes(dst, (a And (Not FILE_ATTRIBUTES_SPECIAL)))
End Sub

'--- The temporary file beside an existing target (T5.1) ---

'The temporary file for an existing target: "<name>.EasyCopy64.tmp" in its folder, or "EasyCopy64.tmp" there
'when that name would be longer than a file name may be (255 characters).
Public Function TempName(dst As String) As String
  Dim i As Long
  i = InStrRev(dst, PATH_SEP)
  If NameLength(Mid$(dst, (i + 1)) & TEMP_EXT) <= 255 Then
    TempName = (dst & TEMP_EXT)
  Else
    TempName = (Left$(dst, i) & "EasyCopy64" & TEMP_EXT)
  End If
End Function

'True if the target's drive has room for Size bytes beside the old target (1 MB to spare), or if that can't
'be told. Else the old target is deleted before the copy (DeleteOld).
Private Function RoomFor(dst As String, ByVal Size As Currency) As Boolean
  Dim avail As Currency
  RoomFor = True
  If GetFreeSpace(dst, avail) Then RoomFor = (avail >= (Size + SPARE_RAW))
End Function

'No room for a second copy beside the old target (owner, 2026-12-23, T5.5): the old target is deleted first
'and the copy is written as a new file, so it is the same as a copy to a new name (as with ReplaceTarget). A
'read-only, hidden or system file loses those attributes first. A failure is asked about as "the target
'can't be created" (Retry, Skip file, Cancel job); the old target then stays as it was. Returns -1 when the
'old target is gone, else the status to end the file with.
Private Function DeleteOld(Target As String, Client As ICopyClient, Result As COPY_RESULT) As Long
  Dim at As Long, e As Long, a As Long
  Do
    at = GetAttributes(Target)
    If at = NO_ATTRIBUTES Then Exit Do
    If (at And FILE_ATTRIBUTES_SPECIAL) <> 0 Then Call SetAttributes(Target, (at And (Not FILE_ATTRIBUTES_SPECIAL)))
    If RemoveFile(Target) Then Exit Do
    e = FileError
    If (at And FILE_ATTRIBUTES_SPECIAL) <> 0 Then Call SetAttributes(Target, at)
    a = Ask(Client, COPYERR_CREATETARGET, Target, 0, e, Result)
    If a <> COPYANSWER_RETRY Then
      DeleteOld = AnswerStatus(a)
      Exit Function
    End If
  Loop
  DeleteOld = -1
End Function

'Removes a file of this copy (also when read-only); nothing happens if there is none.
Private Sub ClearFile(Path As String)
  Call SetAttributes(Path, FILE_ATTRIBUTE_NORMAL)
  Call RemoveFile(Path)
End Sub

'Puts the finished temporary file in the old target's place with a rename over it. The old file
'is replaced by a new one (owner, 2026-12-23, T5.4): nothing of it carries over (permissions, owner,
'compression, short name, streams); the file has what any new file in that folder gets, and FinishFile then
'sets the source's times and attributes as for every copy. A cut-off copy (IsCut) that holds no more bytes
'than the old target is dropped instead and the old target stays as it was (Result.KeptOld). A failure is
'asked about as "the target can't be created" (Retry, Skip file, Cancel job); with Skip file or Cancel job
'the old target stays.
Private Function ReplaceTarget(tmp As String, Target As String, Info As FILE_INFO, Old As FILE_INFO, Client As ICopyClient, ByVal IsCut As Boolean, Result As COPY_RESULT, ByVal Status As Long, ByVal ToDisk As Boolean) As Long
  Dim e As Long, a As Long, at As Long
  ReplaceTarget = Status
  If IsCut Then
    If Result.Copied <= Old.Size Then
      ClearFile tmp
      Result.KeptOld = True
      Exit Function
    End If
  End If
  'CopyWithSystem may give the temporary file the source's attributes; FinishFile sets them again afterwards.
  If (Info.Attributes And FILE_ATTRIBUTES_SPECIAL) <> 0 Then Call SetAttributes(tmp, FILE_ATTRIBUTE_NORMAL)
  Do
    at = GetAttributes(Target)
    'A read-only, hidden or system file can't be renamed over: those attributes go first (as PrepareTarget).
    If at <> NO_ATTRIBUTES Then
      If (at And FILE_ATTRIBUTES_SPECIAL) <> 0 Then Call SetAttributes(Target, (at And (Not FILE_ATTRIBUTES_SPECIAL)))
    End If
    If RenameFile(tmp, Target, True, ToDisk) Then Exit Do
    e = FileError
    If at <> NO_ATTRIBUTES Then
      If (at And FILE_ATTRIBUTES_SPECIAL) <> 0 Then Call SetAttributes(Target, at)
    End If
    a = Ask(Client, COPYERR_CREATETARGET, Target, 0, e, Result)
    If a <> COPYANSWER_RETRY Then
      'The old target stays. If it is gone, the copy keeps its temporary name rather than being lost too.
      If GetAttributes(Target) <> NO_ATTRIBUTES Then ClearFile tmp
      Result.Copied = 0
      ReplaceTarget = AnswerStatus(a)
      Exit Function
    End If
  Loop
End Function

'The source's timestamps and attributes on the finished target. Returns the status (Cancel job ends it).
Private Function FinishFile(Target As String, Info As FILE_INFO, Client As ICopyClient, ByVal ResetAttributes As Boolean, ByVal IsCut As Boolean, Result As COPY_RESULT, ByVal Status As Long) As Long
  Dim a As Long
  FinishFile = Status
  Do
    If SetFileTimes(Target, Info, (IsCut = False)) Then Exit Do
    a = Ask(Client, COPYERR_TIMESTAMPS, Target, 0, FileError, Result)
    If a = COPYANSWER_IGNORE Then Exit Do
    If a = COPYANSWER_CANCELJOB Then
      FinishFile = COPYRESULT_CANCELLED
      Exit Function
    End If
  Loop
  Do
    If CopyAttributes(Target, Info, ResetAttributes) Then Exit Do
    a = Ask(Client, COPYERR_ATTRIBUTES, Target, 0, FileError, Result)
    If a = COPYANSWER_IGNORE Then Exit Do
    If a = COPYANSWER_CANCELJOB Then
      FinishFile = COPYRESULT_CANCELLED
      Exit Function
    End If
  Loop
End Function
