Attribute VB_Name = "modFile"
Option Explicit

'Files and folders: what the Windows and the Linux version share. The system calls themselves are in modFileWindows.bas and
'modFileLinux.bas, which have the same public procedures (a project has one of them):
'  - Paths are given as the user knows them (no \\?\ form); the modules make of them what the system needs.
'  - A procedure that fails returns False, -1 or NO_HANDLE, and FileError tells the system's error number (Windows' or
'    errno; ErrorText has its text). The ERR_* constants are that system's numbers for the few the program looks at.
'  - Sizes and positions are a raw Currency (bytes / 10000), as everywhere in this program.
'  - Attributes are the FILE_ATTRIBUTE_* bits. Linux has only DIRECTORY, REPARSE_POINT (a symbolic link in a folder's list) and
'    READONLY (nobody may write); Mode has its permissions.

Public Const NO_HANDLE As Long = -1
Public Const NO_ATTRIBUTES As Long = -1

Public Const FILE_ATTRIBUTE_READONLY As Long = &H1
Public Const FILE_ATTRIBUTE_HIDDEN As Long = &H2
Public Const FILE_ATTRIBUTE_SYSTEM As Long = &H4
Public Const FILE_ATTRIBUTE_DIRECTORY As Long = &H10
Public Const FILE_ATTRIBUTE_ARCHIVE As Long = &H20
Public Const FILE_ATTRIBUTE_NORMAL As Long = &H80
Public Const FILE_ATTRIBUTE_REPARSE_POINT As Long = &H400
Public Const FILE_ATTRIBUTE_NOT_CONTENT_INDEXED As Long = &H2000

Public Type FILE_INFO
  Attributes As Long
  Mode As Long             'Linux: the permission bits (Windows: 0)
  Size As Currency         'raw
  Created As LongLong      'times in 100 ns units since 1601 (UTC), as Windows' FILETIME
  Accessed As LongLong
  Written As LongLong
End Type

'True if Path is a folder that exists.
Public Function FolderExists(Path As String) As Boolean
  Dim a As Long
  a = GetAttributes(Path)
  If a <> NO_ATTRIBUTES Then FolderExists = ((a And FILE_ATTRIBUTE_DIRECTORY) <> 0)
End Function

'Folder + name, also when the folder is a root ("D:\", "/").
Public Function JoinPath(Folder As String, Name As String) As String
  If Right$(Folder, 1) = PATH_SEP Then JoinPath = (Folder & Name) Else JoinPath = (Folder & PATH_SEP & Name)
End Function

'A raw size as a Double in bytes. (Exact: the multiplication is done in Currency.)
Public Function SizeInBytes(ByVal Raw As Currency) As Double
  SizeInBytes = CDbl(Raw * 10000@)
End Function
