Attribute VB_Name = "modSystem"
Option Explicit

'Windows API declarations and helpers shared by the form and the controls (the part of CPU-Stress's
'modSystem.bas that the controls need; copied from DiskFiller).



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


Public Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (Destination As Any, Source As Any, ByVal Length As LongPtr)
Public Declare Sub ZeroMemory Lib "kernel32" Alias "RtlZeroMemory" (Destination As Any, ByVal Length As LongPtr)
Public Declare Function CloseHandle Lib "kernel32" (ByVal hObject As LongPtr) As Long
Public Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
Public Declare Function GetCurrentProcessId Lib "kernel32" () As Long

