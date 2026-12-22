' Arrête le serveur du registre lancé en arrière-plan (serve.py).
Option Explicit
Dim wmi, p, n
Set wmi = GetObject("winmgmts:\\.\root\cimv2")
n = 0
For Each p In wmi.ExecQuery("SELECT * FROM Win32_Process WHERE Name LIKE 'python%' AND CommandLine LIKE '%serve.py%'")
    p.Terminate
    n = n + 1
Next
If n = 0 Then
    MsgBox "Le registre n'était pas lancé.", vbInformation, "Registre de l'épaule"
Else
    MsgBox "Registre arrêté.", vbInformation, "Registre de l'épaule"
End If
