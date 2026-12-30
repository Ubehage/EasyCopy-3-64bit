Attribute VB_Name = "modCount"
Option Explicit

'Counts the size of a folder for the main window's source list ("counting..."), a little at a time so the
'window stays responsive: CountStart, then CountStep from a timer until it returns True. One count at a
'time. Only folder listings are read (NextInFolder), never a file; folder links are not followed (as
'the copy, modRun).

Dim m_Folders As Collection   'folders still to list
Dim m_Subfolders As Boolean
Dim m_Total As Double         'bytes
Dim m_Files As Long
Dim m_hFind As LongPtr           'a folder being listed, or 0
Dim m_Folder As String        'that folder

Public Sub CountStart(Path As String, ByVal Subfolders As Boolean)
  CountStop
  Set m_Folders = New Collection
  m_Folders.Add Path
  m_Subfolders = Subfolders
  m_Total = 0
  m_Files = 0
End Sub

Public Sub CountStop()
  If m_hFind <> 0 Then CloseFolder m_hFind
  m_hFind = 0
  Set m_Folders = Nothing
End Sub

'Counts for at most Milliseconds. True when the count is complete (CountBytes, CountFiles).
Public Function CountStep(ByVal Milliseconds As Long) As Boolean
  Dim t As Long, info As FILE_INFO, s As String
  If m_Folders Is Nothing Then
    CountStep = True
    Exit Function
  End If
  t = TickCount()
  Do
    If m_hFind = 0 Then
      If m_Folders.Count = 0 Then
        Set m_Folders = Nothing
        CountStep = True
        Exit Function
      End If
      m_Folder = m_Folders(1)
      m_Folders.Remove 1
      m_hFind = OpenFolder(m_Folder)
      If m_hFind = NO_HANDLE Then m_hFind = 0
    End If
    If m_hFind <> 0 Then
      If NextInFolder(m_hFind, s, info) Then
        If (info.Attributes And FILE_ATTRIBUTE_DIRECTORY) = 0 Then
          m_Files = (m_Files + 1)
          m_Total = (m_Total + SizeInBytes(info.Size))
        ElseIf m_Subfolders And ((info.Attributes And FILE_ATTRIBUTE_REPARSE_POINT) = 0) Then
          m_Folders.Add JoinPath(m_Folder, s)
        End If
      Else
        CloseFolder m_hFind
        m_hFind = 0
      End If
    End If
  Loop While Abs(TickCount() - t) < Milliseconds
End Function

Public Function CountBytes() As Double
  CountBytes = m_Total
End Function

Public Function CountFiles() As Long
  CountFiles = m_Files
End Function
