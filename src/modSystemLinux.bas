Attribute VB_Name = "modSystemLinux"
Option Explicit

'The Linux version of modSystem.bas: the few system calls that every part of the program uses, with the same names.

Public Type POINTAPI
  X As Long
  Y As Long
End Type

Public Type RECT
  Left As Long
  Top As Long
  Right As Long
  Bottom As Long
End Type

Public Type Circle_Pos
  X As Long
  Y As Long
  Radius As Long
End Type

Private Declare Function c_close Lib "libc.so.6" Alias "close" (ByVal Fd As Long) As Long
Private Declare Function c_usleep Lib "libc.so.6" Alias "usleep" (ByVal Microseconds As Long) As Long

Public Declare Sub CopyMemory Lib "libc.so.6" Alias "memmove" (Destination As Any, Source As Any, ByVal Length As LongPtr)
Public Declare Sub ZeroMemory Lib "libc.so.6" Alias "bzero" (Destination As Any, ByVal Length As LongPtr)
Public Declare Function GetCurrentProcessId Lib "libc.so.6" Alias "getpid" () As Long

'Closes a handle of modProcessLinux (a process or a pipe): they are file descriptors.
Public Function CloseHandle(ByVal hObject As LongPtr) As Long
  If c_close(CLng(hObject)) = 0 Then CloseHandle = 1
End Function

Public Sub Sleep(ByVal Milliseconds As Long)
  Call c_usleep(Milliseconds * 1000)
End Sub
