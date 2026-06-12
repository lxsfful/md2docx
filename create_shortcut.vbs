Set WshShell = CreateObject("WScript.Shell")
Set objShell = CreateObject("Shell.Application")
Set objFolder = objShell.Namespace(&H0)  ' Desktop folder
strDesktop = objFolder.Self.Path

Set oShellLink = WshShell.CreateShortcut(strDesktop & "\Markdown转Word.lnk")
oShellLink.TargetPath = "pythonw"
oShellLink.Arguments = """C:\Users\LX\tools\md2docx\gui.py"""
oShellLink.WorkingDirectory = "C:\Users\LX\tools\md2docx"
oShellLink.Description = "Markdown to Word Converter"
oShellLink.Save

WScript.Echo "Shortcut created: " & strDesktop & "\Markdown转Word.lnk"
