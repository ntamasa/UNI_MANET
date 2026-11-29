' PowerPoint export: prezentacio.pptx -> prezentacio.pdf (diák)
' Futtatás:  cscript //nologo export_pdf.vbs
' (A jegyzetes PDF-et a make_notes_pdf.py készíti a prezentacio.pdf-ből és a pptx jegyzeteiből.)
' A pptx-et előbb a TEMP-be másolja: a OneDrive-mappából közvetlenül megnyitva a PowerPoint
' rejtett párbeszédablakot dobhat, és beragad.
Dim fso, sh, dir, tmp, app, p
Set fso = CreateObject("Scripting.FileSystemObject")
Set sh = CreateObject("WScript.Shell")
dir = fso.GetParentFolderName(WScript.ScriptFullName)
tmp = sh.ExpandEnvironmentStrings("%TEMP%") & "\manet_export"
If Not fso.FolderExists(tmp) Then fso.CreateFolder tmp
fso.CopyFile dir & "\prezentacio.pptx", tmp & "\prezentacio.pptx", True
Set app = CreateObject("PowerPoint.Application")
' Open(FileName, ReadOnly, Untitled, WithWindow)
Set p = app.Presentations.Open(tmp & "\prezentacio.pptx", True, False, False)
p.SaveCopyAs tmp & "\prezentacio.pdf", 32          ' ppSaveAsPDF
p.Close
If app.Presentations.Count = 0 Then app.Quit
fso.CopyFile tmp & "\prezentacio.pdf", dir & "\prezentacio.pdf", True
fso.DeleteFolder tmp, True
WScript.Echo "PDF kesz: prezentacio.pdf"
