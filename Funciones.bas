Attribute VB_Name = "Funciones"
Public cnDB1 As Connection
Public cnDB As New ADODB.Connection
Public filePath As String
Public v1 As Variant
Public v2 As Variant
Public Error As Boolean

Public sDatabase As String
Public RutaCuerpo As String
Public RutaResponse As String
Public cartID As String
Public clientID As String
Public sClienteFBP As String
Public sClienteGEM As String
Public sLocationFBP As String
Public sLocationGEM As String
Public sEntityID As String
Public UserSage As String
Public PassSage As String
Public Rbitacora As String
Public sCODETAXGRP As String
Public bitacora As String

Public mSession As AccpacSession
Public mSessMgr As AccpacSessionMgr ' this is useful if you need to use the AccpacMeter
Public UsuariO As String
Public Gempresa As String
Public empresanombre As String
Public RutaAPI As String
Public Exempt As String
Public APLICA As Boolean
Public taxAuthority As String
Public taxClassOriginal As String
Public taxClassFinal As String
Public sINIFile As String
Public muestrafrom As Boolean

Public strColor As String

Public strCategories As String

Public Function conecta(sDatabase As String)
Set cnDB = New Connection
Dim sPassword As String
Dim sServer As String
Dim sUser As String

n = False

sINIFile = App.path & "\" & sDatabase & ".ini"
'MsgBox App.path & "\" & sDatabase & ".ini", vbInformation + vbOKOnly, "Debug"
If Dir(sINIFile) = "" Then
    MsgBox "Configuration file for company '" & sDatabase & "' was not found." & vbCrLf & _
           "Please contact technical support.", vbCritical, "Missing Configuration"
    'End
End If
   sServer = sGetINI(sINIFile, "settings", "server", "?")
   If sServer = "?" Then
      MsgBox "The INI file doesn't exist, please call your System Administrator. A"
      Exit Function
   End If
   sUser = sGetINI(sINIFile, "settings", "User", "?")
   If sUser = "?" Then
      MsgBox "The INI file doesn't exist, please call your System Administrator. B"
      Exit Function
   End If
   sPassword = sGetINI(sINIFile, "settings", "Password", "?")
   sPassword = Desencriptar(sPassword)
   If sPassword = "?" Then
      MsgBox "The INI file doesn't exist, please call your System Administrator. C"
      Exit Function
   End If
   'MsgBox sPassword
    'sPassword = Desencriptar(sPassword)
   RutaCuerpo = sGetINI(sINIFile, "settings", "Body", "?")
   If RutaCuerpo = "?" Then
      MsgBox "The INI file doesn't exist, please call your System Administrator. D"
      Exit Function
   End If
   RutaResponse = sGetINI(sINIFile, "settings", "Response", "?")
   If RutaResponse = "?" Then
      MsgBox "The INI file doesn't exist, please call your System Administrator. E"
      Exit Function
   End If
   
   ''CLIENTID POR COMPAÑÍA 07 08 2025
   sClienteFBP = sGetINI(sINIFile, "settings", "clientIDFBP", "?")
   If sClienteFBP = "?" Then
      MsgBox "The INI file doesn't exist, please call your System Administrator. G"
      Exit Function
   End If
   sClienteGEM = sGetINI(sINIFile, "settings", "clientIDGEM", "?")
   If sClienteGEM = "?" Then
      MsgBox "The INI file doesn't exist, please call your System Administrator. H"
      Exit Function
   End If
   
   ''UBICACIÓN PARA IDENTIFICAR COMPAÑÍA
   sLocationFBP = sGetINI(sINIFile, "settings", "locationFBP", "?")
   If sLocationFBP = "?" Then
      MsgBox "The INI file doesn't exist, please call your System Administrator. I"
      Exit Function
   End If
   sLocationGEM = sGetINI(sINIFile, "settings", "locationGEM", "?")
   If sLocationGEM = "?" Then
      MsgBox "The INI file doesn't exist, please call your System Administrator. J"
      Exit Function
   End If
   
   UserSage = sGetINI(sINIFile, "settings", "userSage", "?")
   If UserSage = "?" Then
      MsgBox "The INI file doesn't exist, please call your System Administrator. K"
      Exit Function
   End If
   
   PassSage = sGetINI(sINIFile, "settings", "PassSage", "?")
   PassSage = Desencriptar(PassSage)
   If PassSage = "?" Then
      MsgBox "The INI file doesn't exist, please call your System Administrator. L"
      Exit Function
   End If
   'MsgBox PassSage
   
   Rbitacora = sGetINI(sINIFile, "settings", "LOG", "?")
   If Rbitacora = "?" Then
      MsgBox "The INI file doesn't exist, please call your System Administrator. M"
      Exit Function
   End If
   
   RutaAPI = sGetINI(sINIFile, "settings", "TaxApi", "?")
   If RutaAPI = "?" Then
      MsgBox "The INI file doesn't exist, please call your System Administrator. N"
      Exit Function
   End If
   
   strColor = sGetINI(sINIFile, "settings", "Color", "?")
   If strColor = "?" Then
      'MsgBox "The INI file doesn't exist, please call your System Administrator. O"
      'Exit Function
      strColor = "0,0,0"
   End If
   
   sCODETAXGRP = sGetINI(sINIFile, "settings", "CodeTaxGrp", "?")
   If sCODETAXGRP = "?" Then
      'MsgBox "The INI file doesn't exist, please call your System Administrator. P"
      'Exit Function
      sCODETAXGRP = "STD" 'DEFAUL STD
   End If

On Error GoTo ErrorSQL

'MsgBox "Driver={SQL Server};Server=" & sServer & ";Database=" & sDatabase & ";UID=" & sUser & ";PWD=" & sPassword
cnDB.Open "Driver={SQL Server};Server=" & sServer & ";Database=" & sDatabase & ";UID=" & sUser & ";PWD=" & sPassword
'MsgBox "successful connection SQL Server", vbInformation, "success"
Exit Function
ErrorSQL:
MsgBox "connection error" & Err.Number & " - " & Err.Description, vbCritical, "Error SQL"
bitacora = Rbitacora & "logTaxesCheck.txt"
Set v1 = CreateObject("Scripting.FileSystemObject")
Set v2 = v1.OpenTextFile(bitacora, 8, True)

v2.WriteLine "************************************************************************************************"
v2.WriteLine "Error Taxes" & "  " & Date & "  " & Time & "  " & UsuariO & "  " & "  -   " & "  ErrorSQL "
v2.WriteLine "No. Error: " & Err.Number & ".  Description: " & Err.Description
v2.WriteLine "************************************************************************************************"
v2.Close
'End

Exit Function
End Function

Public Sub Pause(ByVal nSecond As Single)
   
   Dim t0 As Single
   t0 = Timer
   Do While Timer - t0 < nSecond
      Dim dummy As Integer

      dummy = DoEvents()
      If Timer < t0 Then
         t0 = t0 - CLng(24) * CLng(60) * CLng(60)
      End If
   Loop

End Sub

Public Function Encriptar(cadena) As String
Dim CRYPT_KEY As String
Dim i As Double
Dim j As Double
Dim ls_enctext As String

CRYPT_KEY = "$#C@%&#G%@J#P%#C%#A%#J%#E%#D%#L%#O%#%#%#%&*"

j = Len(cadena)
For i = 1 To j
    ls_enctext = ls_enctext & Mid(CRYPT_KEY, (i Mod 10) + 1, 1)
    ls_enctext = ls_enctext & CStr(Chr(255 - Asc(Mid(cadena, i, 1))))
Next i

Encriptar = ls_enctext

End Function

Public Function Desencriptar(cadena_encriptada) As String
Dim i As Double
Dim j As Double
Dim ls_encchar As String
Dim ls_temp As String
Dim ls_unasstr As String
ls_unasstr = "** Encryption Error **"
Dim lb_ok As Boolean
Dim CRYPT_KEY As String

CRYPT_KEY = "$#C@%&#G%@J#P%#C%#A%#J%#E%#D%#L%#O%#%#%#%&*"

lb_ok = True
j = Len(cadena_encriptada)

If Not j Mod 2 = 1 Then
   ls_temp = ""
   For i = 2 To (j + 1) Step 2
      ls_encchar = Mid(cadena_encriptada, i - 1, 1)
      If Mid(CRYPT_KEY, i / 2 Mod 10 + 1, 1) <> ls_encchar Then
        lb_ok = False
        Exit Function
      End If
      ls_encchar = Mid(cadena_encriptada, i, 1)
      ls_temp = ls_temp & CStr(Chr(255 - Asc(ls_encchar)))
   Next
End If

If lb_ok Then ls_unasstr = ls_temp

Desencriptar = ls_unasstr

End Function

Public Function FileExists(ByVal path As String) As Boolean
    FileExists = (Dir(path) <> "")
End Function
