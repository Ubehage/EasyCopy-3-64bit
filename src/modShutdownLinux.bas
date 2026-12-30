Attribute VB_Name = "modShutdownLinux"
Option Explicit

'"Shut down at end" on Linux: systemd turns the PC off. The user at the PC may do that without a password. A program that has
'asked the system to wait (it saves something) still stops it, as when the user shuts down.
'Rule 9: this ends the session. Test it only in the VM.

Private Const EPERM As Long = 1

'Asks the system to shut down and turn the PC off. Returns 0, or the system's error number if it could not start.
Public Function ShutDownPC() As Long
  Dim a(0 To 2) As String, code As Long
  a(0) = "systemctl"
  a(1) = "--no-ask-password"
  a(2) = "poweroff"
  ShutDownPC = RunProgram(a, code)
  If (ShutDownPC = 0) And (code <> 0) Then ShutDownPC = EPERM
End Function
