' file: Launch_Dashboard.vbs

Option Explicit

Dim WshShell
Dim vbsDir
Dim batPath

Set WshShell = CreateObject("WScript.Shell")

vbsDir = Left(WScript.ScriptFullName, InStrRev(WScript.ScriptFullName, "\"))
batPath = vbsDir & "Launch_Dashboard.bat"

WshShell.CurrentDirectory = vbsDir
WshShell.Run Chr(34) & batPath & Chr(34), 0, False

Set WshShell = Nothing
