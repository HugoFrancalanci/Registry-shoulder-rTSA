' Ouvre le registre dans le navigateur.
' Si le serveur ne répond pas, il est lancé en arrière-plan (pythonw, sans fenêtre),
' puis le site s'ouvre dès qu'il répond. Le serveur reste actif jusqu'à
' « Arrêter le registre.vbs » ou la fermeture de la session Windows.
Option Explicit
Const URL = "http://127.0.0.1:8765/"
Const PYTHONW = "C:\Users\franc\AppData\Local\Programs\Python\Python312\pythonw.exe"
Dim sh, fso, dossier, exe, i
Set sh = CreateObject("WScript.Shell")
Set fso = CreateObject("Scripting.FileSystemObject")
dossier = fso.GetParentFolderName(WScript.ScriptFullName)

Function Repond()
    Dim h
    On Error Resume Next
    Set h = CreateObject("MSXML2.ServerXMLHTTP.6.0")
    h.setTimeouts 500, 500, 1000, 1000
    h.open "GET", URL & "api/etat", False
    h.send
    Repond = (Err.Number = 0 And h.status = 200)
    On Error GoTo 0
End Function

If Not Repond() Then
    exe = PYTHONW
    If Not fso.FileExists(exe) Then exe = "pythonw.exe"
    sh.CurrentDirectory = dossier
    sh.Run """" & exe & """ -I -B """ & dossier & "\serve.py""", 0, False
    For i = 1 To 60
        WScript.Sleep 250
        If Repond() Then Exit For
    Next
    If Not Repond() Then
        MsgBox "Le serveur du registre n'a pas démarré." & vbCrLf & _
               "Voir " & dossier & "\data\serve.log", vbExclamation, "Registre de l'épaule"
        WScript.Quit 1
    End If
End If
sh.Run URL
