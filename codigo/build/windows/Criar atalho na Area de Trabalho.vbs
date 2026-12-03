' Cria um atalho "Bula Fiscal" na Área de Trabalho.
Set fso = CreateObject("Scripting.FileSystemObject")
pasta = fso.GetParentFolderName(WScript.ScriptFullName)
Set sh = CreateObject("WScript.Shell")
desktop = sh.SpecialFolders("Desktop")
Set lnk = sh.CreateShortcut(desktop & "\Bula Fiscal.lnk")
lnk.TargetPath = pasta & "\python\pythonw.exe"
lnk.Arguments = """" & pasta & "\sistema\launcher.py"""
lnk.WorkingDirectory = pasta
lnk.IconLocation = pasta & "\sistema\app\bula.ico,0"
lnk.Description = "Bula Fiscal (HGL)"
lnk.Save
MsgBox "Atalho criado na Área de Trabalho.", 64, "Bula Fiscal"
