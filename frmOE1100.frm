VERSION 5.00
Object = "{20C149FB-A833-44D0-9D43-BCF8C5F39BB9}#1.0#0"; "AccpacOE1100.ocx"
Begin VB.Form frmOE1100 
   Caption         =   "O/E Order Entry"
   ClientHeight    =   10440
   ClientLeft      =   120
   ClientTop       =   405
   ClientWidth     =   15225
   Icon            =   "frmOE1100.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   10440
   ScaleWidth      =   15225
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtVersion 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H8000000F&
      BorderStyle     =   0  'None
      Height          =   405
      Left            =   13920
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      TabIndex        =   4
      Text            =   "frmOE1100.frx":1542
      Top             =   1680
      Width           =   735
   End
   Begin VB.CommandButton cmdCancel 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Cancel Taxes"
      Height          =   375
      Left            =   11520
      MaskColor       =   &H00FFFFFF&
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   9360
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.CommandButton cmdCheck 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Test Taxes"
      Enabled         =   0   'False
      Height          =   375
      Left            =   8520
      MaskColor       =   &H00FFFFFF&
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   9360
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.CommandButton cmdUpdate 
      BackColor       =   &H00C0C0C0&
      Caption         =   "Include Taxes"
      Enabled         =   0   'False
      Height          =   375
      Left            =   10080
      MaskColor       =   &H00FFFFFF&
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   9360
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.TextBox txtOrder 
      Height          =   375
      Left            =   9120
      TabIndex        =   0
      Top             =   4080
      Visible         =   0   'False
      Width           =   2415
   End
   Begin AccpacOE1100.AccpacOE1100UICtrl AccpacOE1100UICtrl1 
      Height          =   9930
      Left            =   240
      TabIndex        =   5
      Top             =   120
      Width           =   14775
      _ExtentX        =   26061
      _ExtentY        =   17515
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      MaskColor       =   -2147483633
   End
End
Attribute VB_Name = "frmOE1100"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim xPointer As Integer
Dim jsonText As String
Public nombrearchivo As String
Public WithEvents DataSourceDetails As ACCPACDSControl
Attribute DataSourceDetails.VB_VarHelpID = -1
Public WithEvents DataSourceHeader As ACCPACDSControl
Attribute DataSourceHeader.VB_VarHelpID = -1
Public WithEvents DataSourceArticuloImpuesto As ACCPACDSControl
Attribute DataSourceArticuloImpuesto.VB_VarHelpID = -1
Dim ctlLock As ACCPACControl
Dim NoOrder As String

Dim BolEstaActualizando As Boolean

Public Sub GenerateJSON(update As Boolean)
    On Error GoTo ErrorGenerateJSON
    Error = False
    Dim JsonTexto  As String
    Dim Fichero As Integer
    Dim archivo As String
    Dim ssql As String
    Dim ssql2 As String
    Dim rsOrderH As Recordset
    Dim rsOrderD As Recordset
    Set rsOrderH = New ADODB.Recordset
    Set rsOrderD = New ADODB.Recordset
    Dim facilityNumber As String
    Dim testTransaction As Boolean
    Dim deliveredBySeller As Boolean
    Dim pickup As Boolean
    Dim Committed As Boolean
    Dim FromAddress1 As String
    Dim FromAddress2 As String
    Dim FromCity As String
    Dim FromZip As String
    Dim FromState As String
    Dim ToAddress1 As String
    Dim ToAddress2 As String
    Dim ToCity As String
    Dim ToZip As String
    Dim ToState As String
    Dim ToCountry As String
    Dim InvoicePreTaxTotal As Double
    Dim InvoiceTaxAmt As Double
    Dim InvoiceTotal As Double
    Dim TaxRateForZip As String
    Dim PlantID As String
    Dim isLast As Boolean
    Dim exemptItem As Boolean
    Dim exemptArray() As String
    Dim i As Integer
    Dim ItemNo As String
    Dim PriceItem As Double
    Dim QuantityItem As Double
    Dim conteo As Integer

    ssql = "select a.[LOCATION] as UBICACION,a.* ,"
    ssql = ssql & " ISNULL(B.Address1,B1.Address1)ADDRESS1, ISNULL(B.Address2,B1.ADDRESS2)ADDRESS2,"
    ssql = ssql & " ISNULL(B.City,B1.CITY) CITY, ISNULL(B.ZIP,B1.ZIP) ZIP, ISNULL(B.[STATE],B1.[STATE]) [STATE]"
    ssql = ssql & " from OEORDH a"
    ssql = ssql & " LeFT OUTER JOIN OEORDD A1 on a.ORDUNIQ=A1.ORDUNIQ"
    ssql = ssql & " left outer join ICLOC b on a.[LOCATION]=b.[LOCATION]"
    ssql = ssql & " left outer join ICLOC B1 on A1.[LOCATION]=B1.[LOCATION]"
    ssql = ssql & " where ORDNUMBER='" & NoOrder & "' and  type=1"
    rsOrderH.Open ssql, cnDB, adOpenStatic, adLockReadOnly
    If rsOrderH.EOF = False And rsOrderH.BOF = False Then
        If rsOrderH!COMPLETE <> 1 And rsOrderH!COMPLETE <> 2 Then
            MsgBox "The sales order number " & NoOrder & "  is complete and can't be processed.", vbExclamation + vbOKOnly, "Error"
            Error = True
            Exit Sub
        End If
        ' Header values
        JsonTexto = "{ " & vbCrLf
        JsonTexto = JsonTexto & """facilityNumber"":""0""," & vbCrLf
        JsonTexto = JsonTexto & """testTransaction"":true," & vbCrLf
        
        JsonTexto = JsonTexto & """clientID"":""" & clientID & """," & vbCrLf
        
        JsonTexto = JsonTexto & """customerID"":""" & Trim(rsOrderH!Customer) & """," & vbCrLf ' no. cliente
        JsonTexto = JsonTexto & """cartID"":""" & Trim(rsOrderH!ORDNUMBER) & """," & vbCrLf 'config
        ''31 07 2025 ENTITY_ID
        If Gempresa = "TSTDB" Or Gempresa = "LIGDB" Then
            JsonTexto = JsonTexto & """entity_id"":""" & Trim(rsOrderH![ubicacion]) & """," & vbCrLf
        Else
            JsonTexto = JsonTexto & """entity_id"":""" & Trim(Gempresa) & """," & vbCrLf
        End If
        ''11 08 2025 SOURCE
        JsonTexto = JsonTexto & """SourceID"":""Sage300""," & vbCrLf
        '
        JsonTexto = JsonTexto & """deliveredBySeller"":true," & vbCrLf
        JsonTexto = JsonTexto & """pickup"":false," & vbCrLf
        If update = False Then
            JsonTexto = JsonTexto & """Committed"":false," & vbCrLf
        Else
            JsonTexto = JsonTexto & """Committed"":true," & vbCrLf
        End If
        If Trim(rsOrderH![ubicacion]) = "" Then
            'MsgBox "Please enter the location", vbCritical, "Error"
            'Error = True
            'Unload Me
            ''SE GENERA ISNULL EN SQL PARA TENER LOS VALORES AUN CUANDO UBICACION ESTÁ VACIA EN HEADER
            JsonTexto = JsonTexto & """FromAddress1"":""" & Trim(rsOrderH!Address1) & """," & vbCrLf
            JsonTexto = JsonTexto & """FromAddress2"":""" & Trim(rsOrderH!Address2) & """," & vbCrLf
            JsonTexto = JsonTexto & """FromCity"":""" & Trim(rsOrderH!City) & """," & vbCrLf
            JsonTexto = JsonTexto & """FromZip"":""" & Trim(rsOrderH!ZIP) & """," & vbCrLf
            JsonTexto = JsonTexto & """FromState"":""" & Trim(rsOrderH!State) & """," & vbCrLf
            ''SE GENERA ISNULL EN SQL PARA TENER LOS VALORES AUN CUANDO UBICACION ESTÁ VACIA EN HEADER
        Else
            JsonTexto = JsonTexto & """FromAddress1"":""" & Trim(rsOrderH!Address1) & """," & vbCrLf
            JsonTexto = JsonTexto & """FromAddress2"":""" & Trim(rsOrderH!Address2) & """," & vbCrLf
            JsonTexto = JsonTexto & """FromCity"":""" & Trim(rsOrderH!City) & """," & vbCrLf
            JsonTexto = JsonTexto & """FromZip"":""" & Trim(rsOrderH!ZIP) & """," & vbCrLf
            JsonTexto = JsonTexto & """FromState"":""" & Trim(rsOrderH!State) & """," & vbCrLf
        End If
        
        JsonTexto = JsonTexto & """ToAddress1"":""" & Trim(rsOrderH!SHPADDR1) & """," & vbCrLf
        JsonTexto = JsonTexto & """ToAddress2"":""" & Trim(rsOrderH!SHPADDR2) & """," & vbCrLf
        JsonTexto = JsonTexto & """ToCity"":""" & Trim(rsOrderH!SHPCITY) & """," & vbCrLf
        JsonTexto = JsonTexto & """ToZip"":""" & Trim(rsOrderH!SHPZIP) & """," & vbCrLf
        JsonTexto = JsonTexto & """ToState"":""" & Trim(rsOrderH!SHPSTATE) & """," & vbCrLf
        JsonTexto = JsonTexto & """ToCountry"":""" & Trim(rsOrderH!SHPCOUNTRY) & """," & vbCrLf
        JsonTexto = JsonTexto & """cart"":[" & vbCrLf
        'ITEM VALUES
        conteo = 0
        ssql2 = "Select * from OEORDD where ORDUNIQ='" & Trim(rsOrderH!ORDUNIQ) & "'"
        rsOrderD.Open ssql2, cnDB, adOpenStatic, adLockReadOnly
        If rsOrderD.EOF = False And rsOrderD.BOF = False Then
            exemptArray = Split(Exempt, ",")
            rsOrderD.MoveFirst
            Do While rsOrderD.EOF = False
                conteo = conteo + 1
                If conteo = rsOrderD.RecordCount Then
                    isLast = True
                Else
                    isLast = False
                End If
                exemptItem = False
                ItemNo = IIf(Trim(rsOrderD!LINETYPE) = "1", Trim(rsOrderD!Item), Trim(rsOrderD!MISCCHARGE))
                If Trim(rsOrderD!LINETYPE) = "1" Then
                    PriceItem = (rsOrderD!EXTINVMISC - rsOrderD!INVDISC)
                    If rsOrderD!QTYORDERED = 0 Then
                        PriceItem = rsOrderD!UNITPRICE
                    Else
                        PriceItem = (PriceItem / rsOrderD!QTYORDERED)
                    End If
                Else
                    PriceItem = (rsOrderD!EXTINVMISC - rsOrderD!INVDISC)
                End If
                QuantityItem = IIf(Trim(rsOrderD!LINETYPE) = "1", rsOrderD!QTYORDERED, "1.00")
                For i = LBound(exemptArray) To UBound(exemptArray) ' Verificar si TAUTH1 está en el array de Exempt
                    If UCase(Trim(exemptArray(i))) = Trim(rsOrderD!TAUTH1) Then
                        exemptItem = True
                        Exit For
                    End If
                Next i
                JsonTexto = JsonTexto & CrearItem(ItemNo, _
                            PriceItem, _
                            QuantityItem, _
                            "0", _
                            Trim(rsOrderD!TAUTH1), _
                            exemptItem, _
                            Trim(rsOrderD!LINENUM), _
                            isLast, _
                            CategoryName(Trim(rsOrderD!category)))
                rsOrderD.MoveNext
            Loop
            JsonTexto = Left$(JsonTexto, Len(JsonTexto))
            JsonTexto = JsonTexto & "]" & vbCrLf
            JsonTexto = JsonTexto & "}" & vbCrLf
        End If
        Fichero = FreeFile
        nombrearchivo = ""
        If update = False Then
            nombrearchivo = sDatabase & "_" & NoOrder & "_Check_" & "_" & Year(Date) & IIf(Month(Date) < 10, "0" & Month(Date), Month(Date)) & IIf(Day(Date) < 10, "0" & Day(Date), Day(Date)) & "_" & Format(Time(), "hhmmss") & ".json"
        Else
            nombrearchivo = sDatabase & "_" & NoOrder & "_Upd_" & "_" & Year(Date) & IIf(Month(Date) < 10, "0" & Month(Date), Month(Date)) & IIf(Day(Date) < 10, "0" & Day(Date), Day(Date)) & "_" & Format(Time(), "hhmmss") & ".json"
        End If
        archivo = RutaCuerpo & nombrearchivo 'save JSON
        Open archivo For Output As #Fichero
        Print #Fichero, JsonTexto
        Close #Fichero
        Dim command As String
        Dim returnValue As Double
        If update = False Then
            command = "cmd.exe /c node """ & RutaAPI & """ get_tax """ & archivo & """"
        Else
            command = "cmd.exe /c node """ & RutaAPI & """ post_tax """ & archivo & """"
        End If
        returnValue = Shell(command, vbHide)
        
        Call Pause(2)
        
        Dim jsonFile As String
        Dim intNoRevision As Integer
        
        intNoRevision = 0
        
        jsonFile = RutaResponse & "Response_" & nombrearchivo
        
MonitoreaResponse:
        
        If FileExists(jsonFile) Then
            'MsgBox "The file exists."
            GoTo ContinuaProceso
        Else
            If intNoRevision < 8 Then
                'MsgBox "The file does not exist."
                intNoRevision = intNoRevision + 1
                'MsgBox "intRevision " & intNoRevision
                Call Pause(1)
                GoTo MonitoreaResponse
            Else
                'CONTINUE TO ERROR
                'MsgBox "Pasa a error"
                'MsgBox "intRevision " & intNoRevision
                Error = True
                MsgBox "Error GenerateJSON  53: No response obtained. Please try again.", vbCritical
                Exit Sub
            End If
        End If

ContinuaProceso:
        
        jsonText = LeerArchivo(jsonFile) ' Leer JSON
        If jsonText <> "" Then ' Verificar si el JSON es válido
            LeerJSON (update)
        Else
            MsgBox "An error occurred while reading the JSON file response.", vbCritical, "Error"
            Error = True
        End If
    Else
        MsgBox "The sales order number " & NoOrder & "  doesn't exist", vbExclamation + vbOKOnly, "warning"
        Error = True
        Exit Sub
    End If
    ' Cerrar conexión
    rsOrderH.Close
    rsOrderD.Close
    Set rsOrderH = Nothing
    Set rsOrderD = Nothing
    Exit Sub

ErrorGenerateJSON:
Error = True ' Si se ejecuta con error, retorna True
If Err.Number = 53 Then
    MsgBox "Error GenerateJSON  " & Err.Number & ": No response obtained. Please try again.", vbCritical
    If update = False Then
        bitacora = Rbitacora & "logTaxesCheck.txt"
    Else
        bitacora = Rbitacora & "logTaxesUpdate.txt"
    End If
    Set v1 = CreateObject("Scripting.FileSystemObject")
    Set v2 = v1.OpenTextFile(bitacora, 8, True)
    
    v2.WriteLine "************************************************************************************************"
    v2.WriteLine "Error Taxes" & "  " & Date & "  " & Time & "  " & UsuariO & "  " & NoOrder & "  ErrorGenerateJSON "
    v2.WriteLine "No. Error: " & Err.Number & ".  Description: " & Err.Description
    v2.WriteLine "************************************************************************************************"
    v2.Close
    Exit Sub
Else
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical
    If update = False Then
        bitacora = Rbitacora & "logTaxesCheck.txt"
    Else
        bitacora = Rbitacora & "logTaxesUpdate.txt"
    End If
    Set v1 = CreateObject("Scripting.FileSystemObject")
    Set v2 = v1.OpenTextFile(bitacora, 8, True)
    
    v2.WriteLine "************************************************************************************************"
    v2.WriteLine "Error Taxes" & "  " & Date & "  " & Time & "  " & UsuariO & "  " & NoOrder & "  ErrorGenerateJSON "
    v2.WriteLine "No. Error: " & Err.Number & ".  Description: " & Err.Description
    v2.WriteLine "************************************************************************************************"
    v2.Close
End If

If Not rsOrderH Is Nothing Then
    If rsOrderH.State = adStateOpen Then rsOrderH.Close
    Set rsOrderH = Nothing
End If

If Not rsOrderD Is Nothing Then
    If rsOrderD.State = adStateOpen Then rsOrderD.Close
    Set rsOrderD = Nothing
End If

If Not cnDB Is Nothing Then
    If cnDB.State = adStateOpen Then cnDB.Close
    Set cnDB = Nothing
End If
End Sub

Private Function CrearItem(itemID As String, Precio As Double, Cantidad As Double, LineTaxAmt As String, TaxCode As Variant, Exento As Boolean, seqNo As String, EsUltimo As Boolean, sCategory As String) As String
    Dim Texto As String
    Texto = "{ " & vbCrLf
    Texto = Texto & """ItemID"":""" & itemID & """," & vbCrLf
    Texto = Texto & """TaxCode"":""" & sCategory & """," & vbCrLf
    Texto = Texto & """Price"":" & Precio & "," & vbCrLf
    Texto = Texto & """Quantity"":" & Format(Cantidad, "0.000000") & "," & vbCrLf
    Texto = Texto & """Exempt"":" & IIf(Exento, "true", "false") & "," & vbCrLf
    Texto = Texto & """LineTaxAmt"":""" & LineTaxAmt & """," & vbCrLf
    Texto = Texto & """seqno"":""" & seqNo & """" & vbCrLf
    '''NO SE USA ITEMCAT, SE VA A TAXCODE
    '''Texto = Texto & """ItemCat"":""" & sCategory & """" & vbCrLf
    Texto = Texto & "}"
    ' Agregar coma si no es el último elemento
    If Not EsUltimo Then Texto = Texto & ","
    Texto = Texto & vbCrLf

    CrearItem = Texto
End Function

Sub SaveToFile(ByVal filePath As String, ByVal content As String)
    Dim fileNum As Integer
    fileNum = FreeFile
    Open filePath For Output As #fileNum
    Print #fileNum, content
    Close #fileNum
End Sub

Private Sub AccpacOE1100UICtrl1_OnUIAppClosed()
    Dim frm As Form
    For Each frm In Forms
        Unload frm
        Set frm = Nothing
    Next
    End
End Sub

Private Sub AccpacOE1100UICtrl1_OnUIAppOpened()
Set DataSourceDetails = AccpacOE1100UICtrl1.UIDSControls("adsOEORDD")
Set DataSourceHeader = AccpacOE1100UICtrl1.UIDSControls("adsOEORDH")
Set ctlLock = AccpacOE1100UICtrl1.UIAppControls("APP_Save_Button")
End Sub

Private Sub cmdCancel_Click()
Screen.MousePointer = vbHourglass

If Trim(DataSourceHeader.Fields.FieldByName("ORDNUMBER").value) <> "*** NEW ***" And Trim(DataSourceHeader.Fields.FieldByName("TYPE").value) = "1" And Trim(DataSourceHeader.Fields.FieldByName("ORDNUMBER").value) <> "" Then
    'NUEVA EMPRESA 01 12 2025
    If Gempresa = "LIGDB" Or Gempresa = "TSTDB" Then
        '' ENTITY ID & CLIENT ID IDENTIFICADOS POR UBICACIÓN 07 08 2025
        If Trim(DataSourceHeader.Fields.FieldByName("LOCATION").value) <> "" Then
            If Left(Trim(DataSourceHeader.Fields.FieldByName("LOCATION").value), 3) = sLocationFBP Then
                clientID = sClienteFBP
                sEntityID = sLocationFBP
            ElseIf Left(Trim(DataSourceHeader.Fields.FieldByName("LOCATION").value), 3) = sLocationGEM Then
                clientID = sClienteGEM
                sEntityID = sLocationGEM
            Else
                clientID = 0
                sEntityID = "X"
                MsgBox "Company not configured to run tax calculations.", vbCritical + vbOKOnly, "Company - Location"
                Screen.MousePointer = vbNormal
                Exit Sub
            End If
        Else
            MsgBox "Enter the location value in the order header field", vbCritical + vbOKOnly, "Company - Location"
            Screen.MousePointer = vbNormal
            Exit Sub
        End If
        '' ENTITY ID & CLIENT ID IDENTIFICADOS POR UBICACIÓN 07 08 2025
    Else 'EMPRESA
        clientID = sClienteFBP
        sEntityID = sLocationFBP
    End If 'EMPRESA
    NoOrder = Trim(DataSourceHeader.Fields.FieldByName("ORDNUMBER").value)
    If MsgBox("Do you want to cancel this order?", vbYesNo + vbQuestion, "warning") = vbYes Then
        Call GenerateJSONCancel
    End If
Else
    MsgBox "Enter the sales order number", vbExclamation + vbOKOnly, "Warning"
End If
Screen.MousePointer = vbDefault
End Sub

Private Sub cmdCheck_Click()
muestrafrom = True
'NO EN USO, SE PROCRESA EN AUTOMÁTICO
'VERSION 1.1 SE PROCESA AL ASENTAR, NO CON BOTÓN
'cmdCheck.Enabled = False
'cmdUpdate.Enabled = False
'cmdCancel.Enabled = False
Screen.MousePointer = vbHourglass
'' ENTITY ID & CLIENT ID IDENTIFICADOS POR UBICACIÓN 07 08 2025
If Trim(DataSourceHeader.Fields.FieldByName("LOCATION").value) <> "" Then
    If Left(Trim(DataSourceHeader.Fields.FieldByName("LOCATION").value), 3) = sLocationFBP Then
        clientID = sClienteFBP
        sEntityID = sLocationFBP
    ElseIf Left(Trim(DataSourceHeader.Fields.FieldByName("LOCATION").value), 3) = sLocationGEM Then
        clientID = sClienteGEM
        sEntityID = sLocationGEM
    Else
        clientID = 0
        sEntityID = "X"
        MsgBox "Company not configured to run tax calculations.", vbCritical + vbOKOnly, "Company - Location"
        Screen.MousePointer = vbNormal
        Exit Sub
    End If
Else
    MsgBox "Enter the location value in the order header field", vbCritical + vbOKOnly, "Company - Location"
    Screen.MousePointer = vbNormal
    Exit Sub
End If
'' ENTITY ID & CLIENT ID IDENTIFICADOS POR UBICACIÓN 07 08 2025

If Trim(DataSourceHeader.Fields.FieldByName("ORDNUMBER").value) <> "*** NEW ***" And Trim(DataSourceHeader.Fields.FieldByName("TYPE").value) = "1" And Trim(DataSourceHeader.Fields.FieldByName("ORDNUMBER").value) <> "" Then
    NoOrder = Trim(DataSourceHeader.Fields.FieldByName("ORDNUMBER").value)
    Call GenerateJSON(False)
Else
    MsgBox "Enter the sales order number", vbExclamation + vbOKOnly, "warning"
End If
Screen.MousePointer = vbDefault
'VERSION 1.1 SE PROCESA AL ASENTAR, NO CON BOTÓN
'cmdUpdate.Enabled = True
'cmdCheck.Enabled = True
'cmdCancel.Enabled = True
End Sub

Private Sub cmdUpdate_Click()
muestrafrom = False
'VERSION 1.1 SE PROCESA AL ASENTAR, NO CON BOTÓN
'cmdCheck.Enabled = False
'cmdUpdate.Enabled = False
'cmdCancel.Enabled = False
Screen.MousePointer = vbHourglass

'NUEVA EMPRESA 01 12 2025
If Gempresa = "LIGDB" Or Gempresa = "TSTDB" Then
    '' ENTITY ID & CLIENT ID IDENTIFICADOS POR UBICACIÓN 07 08 2025
    If Trim(DataSourceHeader.Fields.FieldByName("LOCATION").value) <> "" Then
        If Left(Trim(DataSourceHeader.Fields.FieldByName("LOCATION").value), 3) = sLocationFBP Then
            clientID = sClienteFBP
            sEntityID = sLocationFBP
        ElseIf Left(Trim(DataSourceHeader.Fields.FieldByName("LOCATION").value), 3) = sLocationGEM Then
            clientID = sClienteGEM
            sEntityID = sLocationGEM
        Else
            clientID = 0
            sEntityID = "X"
            MsgBox "Company not configured to run tax calculations.", vbCritical + vbOKOnly, "Company - Location"
            Screen.MousePointer = vbNormal
            Exit Sub
        End If
    Else
        MsgBox "Enter the location value in the order header field", vbCritical + vbOKOnly, "Company - Location"
        Screen.MousePointer = vbNormal
        Exit Sub
    End If
    '' ENTITY ID & CLIENT ID IDENTIFICADOS POR UBICACIÓN 07 08 2025
Else
    clientID = sClienteFBP
    sEntityID = sLocationFBP
End If

If Trim(DataSourceHeader.Fields.FieldByName("ORDNUMBER").value) <> "*** NEW ***" And Trim(DataSourceHeader.Fields.FieldByName("TYPE").value) = "1" And Trim(DataSourceHeader.Fields.FieldByName("ORDNUMBER").value) <> "" Then
    NoOrder = Trim(DataSourceHeader.Fields.FieldByName("ORDNUMBER").value)
    Call GenerateJSON(False)
    If Error = False Then
        Call UpdatePV(NoOrder)
    End If
    Unload ItemList
Else
    MsgBox "Enter the sales order number", vbExclamation + vbOKOnly, "warning"
End If
Screen.MousePointer = vbDefault
'VERSION 1.1 SE PROCESA AL ASENTAR, NO CON BOTÓN
'cmdUpdate.Enabled = True
'cmdCheck.Enabled = True
'cmdCancel.Enabled = True
End Sub


Private Sub DataSourceArticuloImpuesto_OnRecordChanging(ByVal eReason As AccpacCOMAPI.tagEventReason, pStatus As AccpacCOMAPI.tagEventStatus, ByVal pField As AccpacDataSrc.IAccpacDSField, ByVal pMultipleFields As AccpacDataSrc.IAccpacDSFields)
Dim MatrizCategory() As String
Dim VarCategory As Variant
If APLICA Then
    If IsSomething(eReason) Then
        If IsSomething(pField) Then
            If pField.Name = "TCLASS1" Or pField.Name = "TBASE1" Or pField.Name = "TAMOUNT1" Then
                                
                'NUEVA EMPRESA 01 12 2025
                If Gempresa = "LIGDB" Or Gempresa = "TSTDB" Then
                
                    If Left(Trim(DataSourceHeader.Fields.FieldByName("LOCATION").value), 3) = sLocationFBP Or _
                       Left(Trim(DataSourceHeader.Fields.FieldByName("LOCATION").value), 3) = sLocationGEM Then
                            MsgBox "The tax calculation is performed when the order is posted", vbInformation + vbOKOnly, "Tax calculation"
                            pStatus = STATUS_CANCEL
                    Else
                        DataSourceDetails.GoTop
                        Do
                            
                            If Left(Trim(DataSourceDetails.Fields.FieldByName("LOCATION").value), 3) = sLocationFBP Or _
                               Left(Trim(DataSourceDetails.Fields.FieldByName("LOCATION").value), 3) = sLocationGEM Then
                                     MsgBox "The tax calculation is performed when the order is posted", vbInformation + vbOKOnly, "Tax calculation"
                                     pStatus = STATUS_CANCEL
                            End If
                        Loop While DataSourceDetails.GoNext
                    End If
                    
                Else
                    MsgBox "The tax calculation is performed when the order is posted", vbInformation + vbOKOnly, "Tax calculation"
                            pStatus = STATUS_CANCEL
                End If
PasaCategoria:
                
            End If
            'MsgBox "eReason: " & eReason & vbCrLf & "pField Name: " & pField.Name & vbCrLf & "pField Value: " & pField.value, vbInformation + vbOKOnly, "Información OnRecordChanged"
        End If
    End If
End If
End Sub

Private Sub DataSourceDetails_OnRecordChanged(ByVal eReason As AccpacCOMAPI.tagEventReason, ByVal pField As AccpacDataSrc.IAccpacDSField, ByVal pMultipleFields As AccpacDataSrc.IAccpacDSFields)
If APLICA Then
    Select Case eReason
        Case RSN_UPDATE
            If IsSomething(eReason) Then
                If IsSomething(pField) Then
                    'VERSION 1.1 SE PROCESA AL ASENTAR, NO CON BOTÓN
                    'cmdUpdate.Enabled = False
                    'cmdCheck.Enabled = False
                    'cmdCancel.Enabled = False
                    'NUEVA EMPRESA 01 12 2025
                    If Gempresa = "LIGDB" Or Gempresa = "TSTDB" Then
                        If Left(Trim(DataSourceHeader.Fields.FieldByName("LOCATION").value), 3) = sLocationFBP Or _
                           Left(Trim(DataSourceHeader.Fields.FieldByName("LOCATION").value), 3) = sLocationGEM Then
                                'MsgBox "The tax calculation is performed when the order is posted", vbInformation + vbOKOnly, "Tax calculation"
                                
                                AccpacOE1100UICtrl1.SuppressPostedMessage = True
            
                                DataSourceHeader.FireOnRecordChanged = False
                                DataSourceHeader.FireOnRecordChanging = False
                                
                                DataSourceHeader.Fields.FieldByName("AUTOTAXCAL").value = 1
                                
                                'DataSourceHeader.update
                                
                                AccpacOE1100UICtrl1.SuppressPostedMessage = False
                                DataSourceHeader.FireOnRecordChanged = True
                                DataSourceHeader.FireOnRecordChanging = True
                                
                        Else
    '''                        DataSourceDetails.GoTop
    '''                        Do
    '''                            'MsgBox DataSourceDetails.Fields.FieldByName("LOCATION").value
    '''                            If Left(Trim(DataSourceDetails.Fields.FieldByName("LOCATION").value), 5) = sLocationFBP Or _
    '''                               Left(Trim(DataSourceDetails.Fields.FieldByName("LOCATION").value), 5) = sLocationGEM Then
    '''                                    'MsgBox "The tax calculation is performed when the order is posted", vbInformation + vbOKOnly, "Tax calculation"
    '''                                    '''
    '''                                    AccpacOE1100UICtrl1.SuppressPostedMessage = True
    '''
    '''                                    DataSourceHeader.FireOnRecordChanged = False
    '''                                    DataSourceHeader.FireOnRecordChanging = False
    '''
    '''                                    DataSourceHeader.Fields.FieldByName("AUTOTAXCAL").value = 1
    '''
    '''                                    'DataSourceHeader.update
    '''
    '''                                    AccpacOE1100UICtrl1.SuppressPostedMessage = False
    '''                                    DataSourceHeader.FireOnRecordChanged = True
    '''                                    DataSourceHeader.FireOnRecordChanging = True
    '''                                    '''
    '''                            End If
    '''                        Loop While DataSourceDetails.GoNext
                        End If
                    Else 'EMPRESA
                        '''
                        AccpacOE1100UICtrl1.SuppressPostedMessage = True
    
                        DataSourceHeader.FireOnRecordChanged = False
                        DataSourceHeader.FireOnRecordChanging = False
                        
                        DataSourceHeader.Fields.FieldByName("AUTOTAXCAL").value = 1
                        
                        'DataSourceHeader.update
                        
                        AccpacOE1100UICtrl1.SuppressPostedMessage = False
                        DataSourceHeader.FireOnRecordChanged = True
                        DataSourceHeader.FireOnRecordChanging = True
                        '''
                    End If
                End If
            End If
        Case RSN_FIELDCHANGE
            If IsSomething(eReason) Then
                If IsSomething(pField) Then
                    If pField.Name = "QTYORDERED" Or pField.Name = "UNITPRICE" Or pField.Name = "DISCPER" Or pField.Name = "INVDISC" Then
                        'VERSION 1.1 SE PROCESA AL ASENTAR, NO CON BOTÓN
                        'cmdUpdate.Enabled = False
                        'cmdCheck.Enabled = False
                        'cmdCancel.Enabled = False
                        'NUEVA EMPRESA 01 12 2025
                        If Gempresa = "LIGDB" Or Gempresa = "TSTDB" Then
                            If Left(Trim(DataSourceHeader.Fields.FieldByName("LOCATION").value), 3) = sLocationFBP Or _
                               Left(Trim(DataSourceHeader.Fields.FieldByName("LOCATION").value), 3) = sLocationGEM Then
                                    'MsgBox "The tax calculation is performed when the order is posted", vbInformation + vbOKOnly, "Tax calculation"
                                    '''
                                    AccpacOE1100UICtrl1.SuppressPostedMessage = True
        
                                    DataSourceHeader.FireOnRecordChanged = False
                                    DataSourceHeader.FireOnRecordChanging = False
        
                                    DataSourceHeader.Fields.FieldByName("AUTOTAXCAL").value = 1
        
                                    'DataSourceHeader.update
        
                                    AccpacOE1100UICtrl1.SuppressPostedMessage = False
                                    DataSourceHeader.FireOnRecordChanged = True
                                    DataSourceHeader.FireOnRecordChanging = True
                                    '''
                            Else
    '''                            DataSourceDetails.GoTop
    '''                            Do
    '''                                'MsgBox DataSourceDetails.Fields.FieldByName("LOCATION").value
    '''                                If Left(Trim(DataSourceDetails.Fields.FieldByName("LOCATION").value), 5) = sLocationFBP Or _
    '''                                   Left(Trim(DataSourceDetails.Fields.FieldByName("LOCATION").value), 5) = sLocationGEM Then
    '''                                        'MsgBox "The tax calculation is performed when the order is posted", vbInformation + vbOKOnly, "Tax calculation"
    '''                                         '''
    '''                                        AccpacOE1100UICtrl1.SuppressPostedMessage = True
    '''
    '''                                        DataSourceHeader.FireOnRecordChanged = False
    '''                                        DataSourceHeader.FireOnRecordChanging = False
    '''
    '''                                        DataSourceHeader.Fields.FieldByName("AUTOTAXCAL").value = 1
    '''
    '''                                        'DataSourceHeader.update
    '''
    '''                                        AccpacOE1100UICtrl1.SuppressPostedMessage = False
    '''                                        DataSourceHeader.FireOnRecordChanged = True
    '''                                        DataSourceHeader.FireOnRecordChanging = True
    '''                                        '''
    '''                                End If
    '''                            Loop While DataSourceDetails.GoNext
                            End If
                        Else 'EMPRESA
                            AccpacOE1100UICtrl1.SuppressPostedMessage = True
    
                            DataSourceHeader.FireOnRecordChanged = False
                            DataSourceHeader.FireOnRecordChanging = False
    
                            DataSourceHeader.Fields.FieldByName("AUTOTAXCAL").value = 1
    
                            'DataSourceHeader.update
    
                            AccpacOE1100UICtrl1.SuppressPostedMessage = False
                            DataSourceHeader.FireOnRecordChanged = True
                            DataSourceHeader.FireOnRecordChanging = True
                        End If
                    End If 'name field
                End If
            End If
        Case RSN_DELETE
            If IsSomething(eReason) Then
                'If IsSomething(pField) Then
                    'VERSION 1.1 SE PROCESA AL ASENTAR, NO CON BOTÓN
                    'cmdUpdate.Enabled = False
                    'cmdCheck.Enabled = False
                    'cmdCancel.Enabled = False
                'End If
                'NUEVA EMPRESA 01 12 2025
                If Gempresa = "LIGDB" Or Gempresa = "TSTDB" Then

                    If Left(Trim(DataSourceHeader.Fields.FieldByName("LOCATION").value), 3) = sLocationFBP Or _
                       Left(Trim(DataSourceHeader.Fields.FieldByName("LOCATION").value), 3) = sLocationGEM Then
                            'MsgBox "The tax calculation is performed when the order is posted", vbInformation + vbOKOnly, "Tax calculation"
                            '''
                            AccpacOE1100UICtrl1.SuppressPostedMessage = True
        
                            DataSourceHeader.FireOnRecordChanged = False
                            DataSourceHeader.FireOnRecordChanging = False
                            
                            DataSourceHeader.Fields.FieldByName("AUTOTAXCAL").value = 1
                            
                            'DataSourceHeader.update
                            
                            AccpacOE1100UICtrl1.SuppressPostedMessage = False
                            DataSourceHeader.FireOnRecordChanged = True
                            DataSourceHeader.FireOnRecordChanging = True
                            '''
                    Else
'''                        DataSourceDetails.GoTop
'''                        Do
'''                            'MsgBox DataSourceDetails.Fields.FieldByName("LOCATION").value
'''                            If Left(Trim(DataSourceDetails.Fields.FieldByName("LOCATION").value), 5) = sLocationFBP Or _
'''                               Left(Trim(DataSourceDetails.Fields.FieldByName("LOCATION").value), 5) = sLocationGEM Then
'''                                    'MsgBox "The tax calculation is performed when the order is posted", vbInformation + vbOKOnly, "Tax calculation"
'''                                    '''
'''                                    AccpacOE1100UICtrl1.SuppressPostedMessage = True
'''
'''                                    DataSourceHeader.FireOnRecordChanged = False
'''                                    DataSourceHeader.FireOnRecordChanging = False
'''
'''                                    DataSourceHeader.Fields.FieldByName("AUTOTAXCAL").value = 1
'''
'''                                    'DataSourceHeader.update
'''
'''                                    AccpacOE1100UICtrl1.SuppressPostedMessage = False
'''                                    DataSourceHeader.FireOnRecordChanged = True
'''                                    DataSourceHeader.FireOnRecordChanging = True
'''                                    '''
'''                            End If
'''                        Loop While DataSourceDetails.GoNext
                    End If
                Else 'EMPRESA
                    AccpacOE1100UICtrl1.SuppressPostedMessage = True
                    
                    DataSourceHeader.FireOnRecordChanged = False
                    DataSourceHeader.FireOnRecordChanging = False
                    
                    DataSourceHeader.Fields.FieldByName("AUTOTAXCAL").value = 1
                    
                    'DataSourceHeader.update
                    
                    AccpacOE1100UICtrl1.SuppressPostedMessage = False
                    DataSourceHeader.FireOnRecordChanged = True
                    DataSourceHeader.FireOnRecordChanging = True
                End If
            End If
    End Select
End If
End Sub

Private Sub DataSourceHeader_OnRecordChanged(ByVal eReason As AccpacCOMAPI.tagEventReason, ByVal pField As AccpacDataSrc.IAccpacDSField, ByVal pMultipleFields As AccpacDataSrc.IAccpacDSFields)
Dim sTaxabble As String


If APLICA Then
    Select Case eReason
        Case RSN_ADDNEW, RSN_UPDATE
            If InStr(1, sCODETAXGRP, Trim(DataSourceHeader.Fields.FieldByName("TAXGROUP").value)) Then
                'valida que sea taxable el documento
                sINIFile = App.path & "\" & sDatabase & ".ini"
                sTaxabble = sGetINI(sINIFile, Trim(DataSourceHeader.Fields.FieldByName("TAXGROUP").value), "Taxable", "?") 'LeerValorConfig para saber que es taxable
                If sTaxabble = "?" Then
                    MsgBox "Configuration file for company '" & sDatabase & "' was not found.taxes" & vbCrLf & _
                           "Please contact technical support.", vbCritical, "Missing Configuration"
                End If
                If Trim(DataSourceHeader.Fields.FieldByName("TCLASS1").value) = sTaxabble Then
                
                    '''04 11 2025
                    'Validar que Shipto sea STD y sea taxable 04/11/2025
                    '''If ImpuestosShipTo(DataSourceHeader.Fields.FieldByName("CUSTOMER").value, DataSourceHeader.Fields.FieldByName("SHIPTO").value) = True Then
                    '''COMO YA SE VALIDA QUE EL DOCUMENTO SEA TAXABLE NO SE VALIDA SHIP TO O CLIENTE
                    '''la nueva empresa aplica para todas las ubicaciones
                    If Gempresa = "LIGDB" Or Gempresa = "TSTDB" Then
                    
                        '' ENTITY ID & CLIENT ID IDENTIFICADOS POR UBICACIÓN 07 08 2025
                        If Trim(DataSourceHeader.Fields.FieldByName("LOCATION").value) <> "" Then
                            If Left(Trim(DataSourceHeader.Fields.FieldByName("LOCATION").value), 3) = sLocationFBP Then
                                clientID = sClienteFBP
                                sEntityID = sLocationFBP
                                
                                If Not BolEstaActualizando Then
                                    ''''PROCESO EN BOTÓN
                                    NoOrder = Trim(DataSourceHeader.Fields.FieldByName("ORDNUMBER").value)
                                    'SE MANDA DIRECTO TRUE
                                    Call GenerateJSON(True)
                                    If Error = False Then
                                        Call UpdatePV(NoOrder)
                                    End If
                                    Unload ItemList
                                    ''''PROCESO EN BOTÓN
                                    ''MsgBox eReason & "  - LLAMADA DE CÁLCULO DE IMPUESTOS.", vbInformation, "Debug"''TEST
                                    ''Call UpdatePV(Trim(DataSourceHeader.Fields.FieldByName("ORDNUMBER").value))''TEST
                                    ''MsgBox eReason & "  - ACTUALIZA PV.", vbInformation, "Debug"''TEST
                                    Call Refresh_PV
                                    BolEstaActualizando = False
                                    'cmdCancel.Enabled = False
                                Else
                                    BolEstaActualizando = False
                                End If
                                
                            ElseIf Left(Trim(DataSourceHeader.Fields.FieldByName("LOCATION").value), 3) = sLocationGEM Then
                                clientID = sClienteGEM
                                sEntityID = sLocationGEM
                                
                                If Not BolEstaActualizando Then
                                    ''''PROCESO EN BOTÓN
                                    NoOrder = Trim(DataSourceHeader.Fields.FieldByName("ORDNUMBER").value)
                                    'SE MANDA DIRECTO TRUE
                                    Call GenerateJSON(True)
                                    If Error = False Then
                                        Call UpdatePV(NoOrder)
                                    End If
                                    Unload ItemList
                                    ''''PROCESO EN BOTÓN
                                    ''MsgBox eReason & "  - LLAMADA DE CÁLCULO DE IMPUESTOS.", vbInformation, "Debug"''TEST
                                    ''Call UpdatePV(Trim(DataSourceHeader.Fields.FieldByName("ORDNUMBER").value))''TEST
                                    ''MsgBox eReason & "  - ACTUALIZA PV.", vbInformation, "Debug"''TEST
                                    Call Refresh_PV
                                    BolEstaActualizando = False
                                    'cmdCancel.Enabled = False
                                Else
                                    BolEstaActualizando = False
                                End If
                                
                            Else
                                
                                'FORZAR RE CALCULAR IMPUESTOS EN CERO
                                'If ImpuestosCliente(DataSourceHeader.Fields.FieldByName("CUSTOMER").value, DataSourceHeader.Fields.FieldByName("SHIPTO").value, DataSourceHeader.Fields.FieldByName("TAXGROUP").value) <> DataSourceHeader.Fields.FieldByName("TCLASS1").value Then
                                    Call UpdatePV_NoTax(Trim(DataSourceHeader.Fields.FieldByName("ORDNUMBER").value))
                                    Call Refresh_PV
                                    BolEstaActualizando = False
                                'End If
                                
                                clientID = 0
                                sEntityID = "X"
                                'MsgBox "Company not configured to run tax calculations.", vbCritical + vbOKOnly, "Company - Location"
                                Screen.MousePointer = vbNormal
                                'Exit Sub
                            End If
                        Else
                            '10 SEP 2025
                            'ORDENES DESDE API, EDI, COPIADAS, IMPORTADAS, PUEDEN NO TENER EL VALOR EN HEADER
                            
                            NoOrder = Trim(DataSourceHeader.Fields.FieldByName("ORDNUMBER").value)
                            
                            Dim ssql As String
                            Dim rsUbicacion As Recordset
                            Set rsUbicacion = New Recordset
                            ssql = "select distinct(B.[LOCATION]) [LOCATION] from OEORDH A left outer join OEORDD B on A.ORDUNIQ=B.ORDUNIQ"
                            ssql = ssql & " where ORDNUMBER='" & NoOrder & "' AND B.[LOCATION] IN ('" & sLocationFBP & "','" & sLocationGEM & "')"
                            Debug.Print ssql
                            rsUbicacion.Open ssql, cnDB, adOpenForwardOnly, adLockReadOnly
                            If rsUbicacion.EOF = False And rsUbicacion.BOF = False Then
                                
                                If Left(Trim(rsUbicacion!LOCATION), 5) = sLocationFBP Then
                                    clientID = sClienteFBP
                                    sEntityID = sLocationFBP
                                    
                                    If Not BolEstaActualizando Then
                                        ''''PROCESO EN BOTÓN
                                        NoOrder = Trim(DataSourceHeader.Fields.FieldByName("ORDNUMBER").value)
                                        'SE MANDA DIRECTO TRUE
                                        Call GenerateJSON(True) 'Call GenerateJSON(False)
                                        If Error = False Then
                                            Call UpdatePV(NoOrder)
                                        End If
                                        Unload ItemList
                                        ''''PROCESO EN BOTÓN
                                        ''MsgBox eReason & "  - LLAMADA DE CÁLCULO DE IMPUESTOS.", vbInformation, "Debug"''TEST
                                        ''Call UpdatePV(Trim(DataSourceHeader.Fields.FieldByName("ORDNUMBER").value))''TEST
                                        ''MsgBox eReason & "  - ACTUALIZA PV.", vbInformation, "Debug"''TEST
                                        Call Refresh_PV
                                        BolEstaActualizando = False
                                        'cmdCancel.Enabled = False
                                    Else
                                        BolEstaActualizando = False
                                    End If
                                    
                                ElseIf Left(Trim(rsUbicacion!LOCATION), 5) = sLocationGEM Then
                                    clientID = sClienteGEM
                                    sEntityID = sLocationGEM
                                    
                                    If Not BolEstaActualizando Then
                                        ''''PROCESO EN BOTÓN
                                        NoOrder = Trim(DataSourceHeader.Fields.FieldByName("ORDNUMBER").value)
                                        'SE MANDA DIRECTO TRUE
                                        Call GenerateJSON(True) 'Call GenerateJSON(False)
                                        If Error = False Then
                                            Call UpdatePV(NoOrder)
                                        End If
                                        Unload ItemList
                                        ''''PROCESO EN BOTÓN
                                        ''MsgBox eReason & "  - LLAMADA DE CÁLCULO DE IMPUESTOS.", vbInformation, "Debug"''TEST
                                        ''Call UpdatePV(Trim(DataSourceHeader.Fields.FieldByName("ORDNUMBER").value))''TEST
                                        ''MsgBox eReason & "  - ACTUALIZA PV.", vbInformation, "Debug"''TEST
                                        Call Refresh_PV
                                        BolEstaActualizando = False
                                        'cmdCancel.Enabled = False
                                    Else
                                        BolEstaActualizando = False
                                    End If
                                    
                                Else
                                    clientID = 0
                                    sEntityID = "X"
                                    'MsgBox "Company not configured to run tax calculations.", vbCritical + vbOKOnly, "Company - Location"
                                    Screen.MousePointer = vbNormal
                                    'Exit Sub
                                End If
                                rsUbicacion.Close
                                Set rsUbicacion = Nothing
                            Else
                                'FORZAR RE CALCULAR IMPUESTOS EN CERO
                                'If ImpuestosCliente(DataSourceHeader.Fields.FieldByName("CUSTOMER").value, DataSourceHeader.Fields.FieldByName("SHIPTO").value, DataSourceHeader.Fields.FieldByName("TAXGROUP").value) <> DataSourceHeader.Fields.FieldByName("TCLASS1").value Then
                                    Call UpdatePV_NoTax(Trim(DataSourceHeader.Fields.FieldByName("ORDNUMBER").value))
                                    Call Refresh_PV
                                    BolEstaActualizando = False
                                'End If
                                'NO SE TIENE INFORMACIÓN DE UBICACIÓN EN DETALLE NO APLICA MACRO
                            End If
                            '10 SEP 2025
                            'ORDENES DESDE API, EDI, COPIADAS, IMPORTADAS, PUEDEN NO TENER EL VALOR EN HEADER
                            'MsgBox "Enter the location value in the order header field, then post the order again.", vbCritical + vbOKOnly, "Company - Location"
                            'Screen.MousePointer = vbNormal
                            'Exit Sub
                        End If
                        '' ENTITY ID & CLIENT ID IDENTIFICADOS POR UBICACIÓN 07 08 2025
                    '''04 11 2025
                    '''COMO YA SE VALIDA QUE EL DOCUMENTO SEA TAXABLE NO SE VALIDA SHIP TO O CLIENTE
                    '''End If 'ImpuestosShipTo
                    
                    Else 'empresa
                        '''la nueva empresa aplica para todas las ubicaciones
                        clientID = sClienteFBP
                        sEntityID = sLocationFBP
                        
                        If Not BolEstaActualizando Then
                            ''''PROCESO EN BOTÓN
                            NoOrder = Trim(DataSourceHeader.Fields.FieldByName("ORDNUMBER").value)
                            'SE MANDA DIRECTO TRUE
                            Call GenerateJSON(True) 'Call GenerateJSON(False)
                            If Error = False Then
                                Call UpdatePV(NoOrder)
                            End If
                            Unload ItemList
                            ''''PROCESO EN BOTÓN
                            ''MsgBox eReason & "  - LLAMADA DE CÁLCULO DE IMPUESTOS.", vbInformation, "Debug"''TEST
                            ''Call UpdatePV(Trim(DataSourceHeader.Fields.FieldByName("ORDNUMBER").value))''TEST
                            ''MsgBox eReason & "  - ACTUALIZA PV.", vbInformation, "Debug"''TEST
                            Call Refresh_PV
                            BolEstaActualizando = False
                            'cmdCancel.Enabled = False
                        Else
                            BolEstaActualizando = False
                        End If
                    End If
                    
                    
                End If 'Valida que sea taxable el documento
                
            End If ' TAXGROUP sCODETAXGRP
            
            '    End If
            'End If
        Case RSN_FIELDCHANGE
            If IsSomething(eReason) Then
                If IsSomething(pField) Then
                    'VERSION 1.1 SE PROCESA AL ASENTAR, NO CON BOTÓN
                    'cmdUpdate.Enabled = False
                    'cmdCheck.Enabled = False
                    'cmdCancel.Enabled = False
                End If
            End If
    End Select
    'If IsSomething(eReason) Then
    '    If IsSomething(pField) Then
            'VERSION 1.1 SE PROCESA AL ASENTAR, NO CON BOTÓN
            'cmdUpdate.Enabled = False
            'cmdCheck.Enabled = False
            'cmdCancel.Enabled = False
        'End If
    'End If
End If
End Sub

Private Sub DataSourceHeader_OnRecordChanging(ByVal eReason As AccpacCOMAPI.tagEventReason, pStatus As AccpacCOMAPI.tagEventStatus, ByVal pField As AccpacDataSrc.IAccpacDSField, ByVal pMultipleFields As AccpacDataSrc.IAccpacDSFields)
If IsSomething(eReason) Then
    If IsSomething(pField) Then
        'If Trim(DataSourceHeader.Fields.FieldByName("TAXGROUP").value) = "STD" Then
        If InStr(1, sCODETAXGRP, Trim(DataSourceHeader.Fields.FieldByName("TAXGROUP").value)) Then
            'NUEVA EMPRESA 01 12 2025
            If Gempresa = "LIGDB" Or Gempresa = "TSTDB" Then
            
                If pField.Name = "AUTOTAXCAL" Or pField.Name = "TBASE1" Or pField.Name = "TAMOUNT1" Then
                    If Left(Trim(DataSourceHeader.Fields.FieldByName("LOCATION").value), 3) = sLocationFBP Or _
                       Left(Trim(DataSourceHeader.Fields.FieldByName("LOCATION").value), 3) = sLocationGEM Then
                            MsgBox "The tax calculation is performed when the order is posted", vbInformation + vbOKOnly, "Tax calculation"
                            pStatus = STATUS_CANCEL
                    Else
                        DataSourceDetails.GoTop
                        Do
                            'MsgBox DataSourceDetails.Fields.FieldByName("LOCATION").value
                            If Left(Trim(DataSourceDetails.Fields.FieldByName("LOCATION").value), 3) = sLocationFBP Or _
                               Left(Trim(DataSourceDetails.Fields.FieldByName("LOCATION").value), 3) = sLocationGEM Then
                                     MsgBox "The tax calculation is performed when the order is posted", vbInformation + vbOKOnly, "Tax calculation"
                                     pStatus = STATUS_CANCEL
                            End If
                        Loop While DataSourceDetails.GoNext
                    End If
                End If
                'MsgBox "eReason: " & eReason & vbCrLf & "pField Name: " & pField.Name & vbCrLf & "pField Value: " & pField.value, vbInformation + vbOKOnly, "Tax calculation"
            
            Else 'EMPRESA
            
                If pField.Name = "AUTOTAXCAL" Or pField.Name = "TBASE1" Or pField.Name = "TAMOUNT1" Then
                    MsgBox "The tax calculation is performed when the order is posted", vbInformation + vbOKOnly, "Tax calculation"
                    pStatus = STATUS_CANCEL
                End If

            End If
        End If 'sCODETAXGRP
    End If
End If
End Sub

Private Sub Form_Load()
'MsgBox "Form_Load", vbExclamation, "Warning"
On Error GoTo ErrorLoad
Dim lSignonID As Long

Dim iRed As Integer, iBlue As Integer, iGreen As Integer, iX As Integer
Dim MatrizColores() As String
Dim VarColor As Variant
lSignonID = 0 ' MUST be initialized to 0 since you don't have a signon ID yet
Set mSessMgr = New AccpacSessionMgr
With mSessMgr
 .AppID = "OE"
 .AppVersion = "70A"
 .ProgramName = "OE1100"
 .ServerName = "" ' empty string if running on local computer
 .CreateSession "", lSignonID, mSession ' first argument is the object handle (if you don't have one, pass "")
End With ' mSessMgr
'Call Pause(3)
'MsgBox "With mSessMgr", vbExclamation, "Warning"
Call mSession.GetSignonInfo(UsuariO, Gempresa, empresanombre)
'MsgBox "Call mSession.GetSignonInfo(usuario, Gempresa, empresanombre)", vbExclamation, "Warning"
'Call Pause(3)
sDatabase = Gempresa
'MsgBox sDatabase, vbExclamation, "Warning"
'MsgBox "conecta(Gempresa)", vbExclamation, "Warning"
Me.Caption = Gempresa & " - " & Me.Caption
If Gempresa = "LIGDB" Then
    APLICA = True
End If
If Gempresa = "GENDAT" Then
    APLICA = True
End If
If Gempresa = "TSTDB" Then
    APLICA = True
End If
If Gempresa = "TSTMW" Then
    APLICA = True
End If
If Gempresa = "MWSS" Then
    APLICA = True
End If
If APLICA Then
    Call conecta(Gempresa)
    Me.Caption = Gempresa & " - " & Me.Caption & " *"
    'VERSION 1.1 SE PROCESA AL ASENTAR, NO CON BOTÓN
    'cmdCheck.Visible = True
    'cmdUpdate.Visible = True
    cmdCancel.Visible = True

    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(Rbitacora) Then
       fso.CreateFolder Rbitacora
    End If
    If Not fso.FolderExists(RutaCuerpo) Then
       fso.CreateFolder RutaCuerpo
    End If
    If Not fso.FolderExists(RutaResponse) Then
       fso.CreateFolder RutaResponse
    End If
    iX = 0
    If strColor <> "0,0,0" Then
        MatrizColores = Split(strColor, ",")
        For Each VarColor In MatrizColores
            If iX = 0 Then iRed = CInt(VarColor)
            If iX = 1 Then iGreen = CInt(VarColor)
            If iX = 2 Then iBlue = CInt(VarColor)
            iX = iX + 1
        Next
        frmOE1100.BackColor = RGB(iRed, iGreen, iBlue)
    End If
End If
If APLICA Then
    Call CrearTabla
End If

Exit Sub
ErrorLoad:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "ErrorLoad"
    bitacora = Rbitacora & "logTaxesCheck.txt"
    Set v1 = CreateObject("Scripting.FileSystemObject")
    Set v2 = v1.OpenTextFile(bitacora, 8, True)
    
    v2.WriteLine "************************************************************************************************"
    v2.WriteLine "Error Taxes" & "  " & Date & "  " & Time & "  " & UsuariO & "  " & "  -   " & "  ErrorLoad "
    v2.WriteLine "No. Error: " & Err.Number & ".  Description: " & Err.Description
    v2.WriteLine "************************************************************************************************"
    v2.Close
    'End
Exit Sub
End Sub

Private Sub CrearTabla()
On Error GoTo RutinaError
Dim ssql As String

ssql = "CREATE TABLE [dbo].[ORDTAX]("
ssql = ssql & " [ORDUNIQ] [decimal](19, 0) NOT NULL,"
ssql = ssql & " [ORDNUMBER] [nchar](20) NOT NULL,"
ssql = ssql & " [ORDDATE] [decimal](8, 0) NULL,"
ssql = ssql & " [LOCATION] [nchar](12) NOT NULL,"
ssql = ssql & " [AUDTDATE] [decimal](8, 0) NOT NULL,"
ssql = ssql & " [AUDTTIME] [decimal](8, 0) NOT NULL,"
ssql = ssql & " [AUDTUSER] [nchar](12) NULL,"
ssql = ssql & " [CALCULATED] [smallint] NULL,"
ssql = ssql & " [STATUS] [smallint] NULL,"
ssql = ssql & " [DESCRIPTION] [nchar](150) NULL,"
ssql = ssql & " CONSTRAINT [PK_ORDTAX] PRIMARY KEY CLUSTERED"
ssql = ssql & " ("
ssql = ssql & " [ORDUNIQ] ASC,"
ssql = ssql & " [ORDNUMBER] ASC,"
ssql = ssql & " [LOCATION] ASC,"
ssql = ssql & " [AUDTDATE] ASC,"
ssql = ssql & " [AUDTTIME] Asc"
ssql = ssql & " )WITH (PAD_INDEX = OFF, STATISTICS_NORECOMPUTE = OFF, IGNORE_DUP_KEY = OFF, ALLOW_ROW_LOCKS = ON, ALLOW_PAGE_LOCKS = ON) ON [PRIMARY]"
ssql = ssql & " ) ON [PRIMARY]"
Debug.Print ssql
cnDB.Execute ssql

Exit Sub

RutinaError:
If Err.Number = -2147217900 Then
    'YA EXISTE LA TABLA
Else
    MsgBox Err.Number & " - " & Err.Description, vbCritical + vbOKOnly, "SQL Error"
End If
Resume Next
End Sub

Private Function LeerArchivo(ByVal ruta As String) As String
    Dim fso As Object
    Dim archivo As Object
    Dim contenido As String
    
    ' Crear objeto FileSystem
    Set fso = CreateObject("Scripting.FileSystemObject")
    
    ' Abrir el archivo JSON
    Set archivo = fso.OpenTextFile(ruta, 1)
    
    ' Leer contenido
    contenido = archivo.ReadAll
    archivo.Close
    
    ' Devolver contenido
    LeerArchivo = contenido
End Function

Public Function IsSomething(ByVal vVal As Variant) As Boolean
On Error GoTo Local_Err_Trap
Dim v As Variant

v = vVal
IsSomething = True

Exit Function
Local_Err_Trap:

If Err.Description = "Object variable or With block variable not set" Then
IsSomething = False
End If
End Function

Private Sub Form_Resize()
On Error Resume Next

If frmOE1100.Height < 11300 Then
    frmOE1100.Height = 11300
End If

If frmOE1100.Width < 15540 Then
    frmOE1100.Width = 15540
End If

AccpacOE1100UICtrl1.Height = frmOE1100.Height - 1350
AccpacOE1100UICtrl1.Width = frmOE1100.Width - 750
    ' Ajustar la posición del botón cmdCheck
    'VERSION 1.1 SE PROCESA AL ASENTAR, NO CON BOTÓN
    cmdCheck.Top = ScaleHeight - 750
    cmdCheck.Left = (ScaleWidth - cmdCheck.Width) / 1.75
    cmdUpdate.Top = ScaleHeight - 750
    cmdUpdate.Left = (ScaleWidth - cmdUpdate.Width) / 1.52
    cmdCancel.Top = ScaleHeight - 750
    cmdCancel.Left = (ScaleWidth - cmdCheck.Width) / 1.35
    
    txtVersion.Left = frmOE1100.Width - 1600
    'txtVersion.Top = frmOE1100.Height - 300
End Sub

Private Sub LeerJSON(update As Boolean)
    Error = False
    Dim jsonString As String
    Dim jsonData As Object
    Dim ScriptCtrl As Object
    Dim cartItem As Object
    Dim i As Integer
    Dim itmX As ListItem
    Dim fileNumber As Integer
    Dim taxCodeValue As String
    filePath = RutaResponse & "Response_" & nombrearchivo  ' Ruta del archivo JSON
    ' Leer el archivo JSON
    fileNumber = FreeFile
    Open filePath For Input As #fileNumber
    jsonString = Input$(LOF(fileNumber), fileNumber)
    Close #fileNumber
    Dim key As Variant
    If update = False Then
        If muestrafrom = True Then
            ItemList.Show
        Else
            ItemList.Hide
        End If
    Else
        ItemList.Hide
    End If
    ' Crear el objeto ScriptControl para manejar JSON
    Set ScriptCtrl = CreateObject("MSScriptControl.ScriptControl")
    ScriptCtrl.Language = "JScript"
    
    ' Evaluar el JSON y convertirlo en objeto
    ScriptCtrl.AddCode "var jsonData = " & jsonString
    
    ' Mostrar información general en etiquetas usando ScriptControl
    ItemList.lblClientID.Caption = "ClientID: " & ScriptCtrl.Eval("jsonData.clientID")
    'lblFacilityNumber.Caption = "Facility Number: " & ScriptCtrl.Eval("jsonData.facilityNumber")
    ItemList.lblCustomerID.Caption = "Customer ID: " & ScriptCtrl.Eval("jsonData.customerID")
    ItemList.lblCartID.Caption = "Cart ID: " & ScriptCtrl.Eval("jsonData.cartID")
    ItemList.lblFrom.Caption = "From: " & ScriptCtrl.Eval("jsonData.FromAddress1") & ", " & ScriptCtrl.Eval("jsonData.FromCity") & " (" & ScriptCtrl.Eval("jsonData.FromState") & ")"
    ItemList.lblFromZip.Caption = "From Zip: " & ScriptCtrl.Eval("jsonData.FromZip")
    ItemList.lblTo.Caption = "To: " & ScriptCtrl.Eval("jsonData.ToAddress1") & ", " & ScriptCtrl.Eval("jsonData.ToCity") & " (" & ScriptCtrl.Eval("jsonData.ToState") & ")"
    ItemList.lblInvoicePreTaxTotal.Caption = ScriptCtrl.Eval("jsonData.InvoicePreTaxTotal")
    ItemList.lblInvoiceTotal.Caption = ScriptCtrl.Eval("jsonData.InvoiceTotal")
    ItemList.lblInvoiceTaxAmt.Caption = ScriptCtrl.Eval("jsonData.InvoiceTaxAmt")
    ItemList.lblToZip.Caption = "To Zip: " & ScriptCtrl.Eval("jsonData.ToZip")
    
    ' Configurar columnas del DataGrid
    With ItemList.DataGrid1
        .Cols = 7 ' Definir número de columnas
        .Rows = 2 ' Solo encabezado al inicio
        .FixedRows = 1
        .TextMatrix(0, 0) = "Item ID"
        .TextMatrix(0, 1) = "Tax Code"
        .TextMatrix(0, 2) = "Price"
        .TextMatrix(0, 3) = "Quantity"
        .TextMatrix(0, 4) = "Exempt"
        .TextMatrix(0, 5) = "Line Tax Amt"
        .TextMatrix(0, 6) = "Seq No"
        .ColWidth(2) = 1500 ' Price
        .ColWidth(3) = 1500 ' Quantity
        .ColWidth(5) = 1500 ' Line Tax Amt
    End With
    
    ' Recorrer los artículos del carrito y agregarlos al grid
    Dim cartLength As Integer
    cartLength = ScriptCtrl.Eval("jsonData.cart.length")
    ' Verificar si TaxCode es Null y asignar el valor correspondiente
    If IsNull(ScriptCtrl.Eval("jsonData.cart[" & i & "].TaxCode")) Then
        taxCodeValue = "null"
    Else
        taxCodeValue = ScriptCtrl.Eval("jsonData.cart[" & i & "].TaxCode")
    End If
    For i = 0 To cartLength - 1
        With ItemList.DataGrid1
            .Rows = .Rows + 1 ' Agregar nueva fila
            .TextMatrix(i + 1, 0) = ScriptCtrl.Eval("jsonData.cart[" & i & "].ItemID")
            '.TextMatrix(i + 1, 1) = ScriptCtrl.Eval("jsonData.cart[" & i & "].TaxCode")
            .TextMatrix(i + 1, 1) = taxCodeValue
            .TextMatrix(i + 1, 2) = ScriptCtrl.Eval("jsonData.cart[" & i & "].Price")
            .TextMatrix(i + 1, 3) = ScriptCtrl.Eval("jsonData.cart[" & i & "].Quantity")
            .TextMatrix(i + 1, 4) = IIf(ScriptCtrl.Eval("jsonData.cart[" & i & "].Exempt") = True, "Yes", "No")
            .TextMatrix(i + 1, 5) = ScriptCtrl.Eval("jsonData.cart[" & i & "].LineTaxAmt")
            .TextMatrix(i + 1, 6) = ScriptCtrl.Eval("jsonData.cart[" & i & "].seqno")
        End With
    Next i
    ' Liberar objetos
    Set jsonData = Nothing
    Set ScriptCtrl = Nothing

End Sub

Function JsonDecode(ByVal jsonString As String) As Object
    Dim scriptControl As Object
    Set scriptControl = CreateObject("MSScriptControl.ScriptControl")
    scriptControl.Language = "JScript"
    Set JsonDecode = scriptControl.Eval("(" & jsonString & ")")
    Set scriptControl = Nothing
End Function

Function ConvertToDictionary(jsObject As Object) As Object
    Dim dict As Object
    Dim key As Variant
    
    Set dict = CreateObject("Scripting.Dictionary")

    For Each key In jsObject.Keys
        dict.Add key, jsObject(key)
    Next key

    Set ConvertToDictionary = dict
End Function

Private Sub Form_Move()
    ' Mueve ItemList junto con Form1
    If ItemList.Visible Then
        ItemList.Move Me.Left + Me.Width, Me.Top
    End If
End Sub

Function RemoveLastComma(ByVal JsonTexto As String) As String
    Dim lastComma As Integer
    
    lastComma = InStrRev(JsonTexto, ",")
    
    If lastComma > 0 Then
        Dim nextChar As String
        nextChar = Mid$(JsonTexto, lastComma + 1, 1)
        
        If nextChar = "}" Or nextChar = "]" Then
            JsonTexto = Left$(JsonTexto, lastComma - 1) & Right$(JsonTexto, Len(JsonTexto) - lastComma)
        End If
    End If
    
    RemoveLastComma = JsonTexto
End Function

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    If ItemList.Visible Then
        MsgBox "You cannot close this window while the information window is open.", vbExclamation, "Warning"
        Cancel = True  ' Cancelar el cierre del formulario
    End If
End Sub

Public Sub Form_Unload(Cancel As Integer)
    If ItemList.Visible Then Unload ItemList
    Set ItemList = Nothing
    On Error Resume Next
    If Not cnDB Is Nothing Then
        If cnDB.State = 1 Then cnDB.Close
        Set cnDB = Nothing
    End If
    Unload Me
    End
End Sub

Sub GenerateJSONCancel()
  On Error GoTo ErrorGenerateJSONCancel
    
    Dim JsonTexto  As String
    Dim Fichero As Integer
    Dim archivo As String
    Dim ssql As String
    Dim rsOrderH As Recordset
    'Set rsOrderH = New Recordset
    Set rsOrderH = New ADODB.Recordset
    
    ssql = "select * from OEORDH where ORDNUMBER='" & Trim(DataSourceHeader.Fields.FieldByName("ORDNUMBER").value) & "'"
    rsOrderH.Open ssql, cnDB, adOpenStatic, adLockReadOnly
    If rsOrderH.EOF = False And rsOrderH.BOF = False Then
        ' Asignación de valores Header
        JsonTexto = "{ " & vbCrLf
        JsonTexto = JsonTexto & """CartID"":""" & Trim(rsOrderH!ORDNUMBER) & """," & vbCrLf
        JsonTexto = JsonTexto & """ClientID"":""" & clientID & """" & vbCrLf
        JsonTexto = JsonTexto & "}" & vbCrLf

        ' Guardar el JSON en un archivo
        Fichero = FreeFile
        nombrearchivo = ""
        nombrearchivo = sDatabase & "_" & NoOrder & "_Cancel_" & "_" & Year(Date) & IIf(Month(Date) < 10, "0" & Month(Date), Month(Date)) & IIf(Day(Date) < 10, "0" & Day(Date), Day(Date)) & "_" & Format(Time(), "hhmmss") & ".json"
        archivo = RutaCuerpo & nombrearchivo
        Open archivo For Output As #Fichero
        Print #Fichero, JsonTexto
        Close #Fichero
        Dim command As String
        Dim returnValue As Double

        command = "cmd.exe /c node """ & RutaAPI & """ cancel_tax """ & archivo & """"
        returnValue = Shell(command, vbHide)
        Call Pause(3)
        Dim jsonFile As String
        jsonFile = RutaResponse & "Response_" & nombrearchivo
        jsonText = LeerArchivo(jsonFile) ' Leer JSON
        If jsonText <> "" Then ' Verificar si el JSON es válido
            LeerJSONCancel
        Else
            MsgBox "An error occurred while reading the JSON file.", vbCritical, "Error"
        End If
    Else
        MsgBox "The sales order number " & NoOrder & "  doesn't exist", vbExclamation + vbOKOnly, "warning"
        Exit Sub
    End If
    ' Cerrar conexión
    rsOrderH.Close
    Set rsOrderH = Nothing
    Exit Sub

ErrorGenerateJSONCancel:
If Err.Number = 53 Then
    bitacora = Rbitacora & "logCancelTaxes.txt"
    Set v1 = CreateObject("Scripting.FileSystemObject")
    Set v2 = v1.OpenTextFile(bitacora, 8, True)
    
    v2.WriteLine "************************************************************************************************"
    v2.WriteLine "Error Cancel taxes" & "  " & Date & "  " & Time & "  " & UsuariO & "  " & Trim(txtOrder) & "  ErrorGenerateJSON "
    v2.WriteLine "No. Error: " & Err.Number & ".  Description: " & Err.Description
    v2.WriteLine "************************************************************************************************"
    v2.Close
    MsgBox "Error " & Err.Number & ": No response obtained. Please try again.", vbCritical
    Exit Sub
Else
    MsgBox "An unexpected error occurred. Error " & Err.Number & ": " & Err.Description, vbCritical
End If

' Cerrar y limpiar los recordsets
If Not rsOrderH Is Nothing Then
    If rsOrderH.State = adStateOpen Then rsOrderH.Close
    Set rsOrderH = Nothing
End If
End Sub

Private Sub LeerJSONCancel()
    On Error GoTo LeerJSONCancel ' Iniciar control de errores
    Dim jsonString As String
    Dim jsonData As Object
    Dim ScriptCtrl As Object
    Dim filePath As String
    Dim fileNumber As Integer
    Dim updatedInvoices As Integer
    Dim posInicio As Integer
    Dim posFin As Integer
    Dim valor As String
    filePath = RutaResponse & "Response_" & nombrearchivo  ' Ruta del archivo JSON
    ' Leer el archivo JSON
    fileNumber = FreeFile
    Open filePath For Input As #fileNumber
    jsonString = Input$(LOF(fileNumber), fileNumber)
    Close #fileNumber
    Dim key As Variant
    
    Set ScriptCtrl = CreateObject("MSScriptControl.ScriptControl")
    ScriptCtrl.Language = "JScript"
    
    ScriptCtrl.AddCode "var jsonData = " & jsonString
    posInicio = InStr(jsonString, "UpdatedInvoices:") + Len("UpdatedInvoices:")
    posFin = InStr(posInicio, jsonString, " ")
    
    If posInicio > 0 And posFin > 0 Then
        valor = Mid(jsonString, posInicio, posFin - posInicio)
        updatedInvoices = Val(valor)
        
        If updatedInvoices = 0 Then
            MsgBox "No invoices were canceled." & vbCrLf & jsonString, vbCritical, "Result"
        Else
            MsgBox updatedInvoices & " invoices were canceled. " & vbCrLf & jsonString, vbInformation, "Result"
            bitacora = Rbitacora & "CancelTaxes.txt"
            Set v1 = CreateObject("Scripting.FileSystemObject")
            Set v2 = v1.OpenTextFile(bitacora, 8, True)
            v2.WriteLine "Cancel Taxes" & "  " & NoOrder & "  " & Date & "  " & Time & "  " & UsuariO & "  " & filePath
            v2.Close
        End If
    Else
        MsgBox "The response could not be analyzed." & vbCrLf & jsonString, vbExclamation, "Error"
    End If
    Set jsonData = Nothing
    Set ScriptCtrl = Nothing
Exit Sub

LeerJSONCancel:
    bitacora = Rbitacora & "logCancelTaxes.txt"
    Set v1 = CreateObject("Scripting.FileSystemObject")
    Set v2 = v1.OpenTextFile(bitacora, 8, True)
    
    v2.WriteLine "************************************************************************************************"
    v2.WriteLine "Error Cancel taxes" & "  " & Date & "  " & Time & "  " & UsuariO & "  " & NoOrder & "  errorLeerJSON "
    v2.WriteLine "No. Error: " & Err.Number & ".  Description: " & Err.Description
    v2.WriteLine "************************************************************************************************"
    v2.Close
    MsgBox "An error occurred: " & Err.Description, vbCritical, "Error"
    Set jsonData = Nothing
    Set ScriptCtrl = Nothing
End Sub

Private Function CategoryName(sCategory As String) As String
Dim ssql As String
Dim rsCategoria As Recordset
Set rsCategoria = New Recordset

ssql = "select [DESC] from ICCATG where CATEGORY='" & sCategory & "'"
rsCategoria.Open ssql, cnDB, adOpenForwardOnly, adLockReadOnly
If rsCategoria.EOF = False And rsCategoria.BOF = False Then
    CategoryName = Trim(rsCategoria!Desc)
Else
    CategoryName = sCategory
End If
rsCategoria.Close
Set rsCategoria = Nothing
End Function

Private Sub Refresh_PV()
BolEstaActualizando = True

AccpacOE1100UICtrl1.SuppressPostedMessage = True

DataSourceHeader.FireOnRecordChanged = False
DataSourceHeader.FireOnRecordChanging = False

DataSourceHeader.GoPrev

DataSourceHeader.GoNext

DataSourceHeader.update

DataSourceHeader.Process

DataSourceHeader.update

AccpacOE1100UICtrl1.SuppressPostedMessage = False
DataSourceHeader.FireOnRecordChanged = True
DataSourceHeader.FireOnRecordChanging = True
End Sub
 
Public Function ImpuestosShipTo(IDCliente As String, IDEnviarA As String) As Boolean
Dim ssql As String
Dim rsImpuestosShipTo As Recordset
Set rsImpuestosShipTo = New Recordset
Dim ssql2 As String
Dim rsCliente As Recordset
Set rsCliente = New Recordset
Dim Taxable As String
sINIFile = App.path & "\" & sDatabase & ".ini"
ssql = "select TAXSTTS1,CODETAXGRP,IDCUST from ARCUS WHERE IDCUST='" & IDCliente & "' " ' ver si cliente es taxable
rsCliente.Open ssql, cnDB, adOpenForwardOnly, adLockReadOnly
If rsCliente.EOF = False And rsCliente.BOF = False Then
    Taxable = sGetINI(sINIFile, Trim(rsCliente!CODETAXGRP), "Taxable", "?") 'LeerValorConfig para saber que es taxable
    If Taxable = "?" Then
        MsgBox "Configuration file for company '" & sDatabase & "' was not found.taxes" & vbCrLf & _
               "Please contact technical support.", vbCritical, "Missing Configuration"
        'End
    End If
    If InStr("," & Taxable & ",", "," & Trim(rsCliente!TAXSTTS1) & ",") > 0 Then ' si el cliente es taxable validamos shipTo
        
        If IDEnviarA <> "" Then ' no hay ship to
            ssql = "select IDCUST,IDCUSTSHPT,CODETAXGRP,TAXSTTS1 from ARCSP WHERE IDCUST='" & IDCliente & "' AND IDCUSTSHPT='" & IDEnviarA & "'"
            rsImpuestosShipTo.Open ssql, cnDB, adOpenForwardOnly, adLockReadOnly
            If rsImpuestosShipTo.EOF = False And rsImpuestosShipTo.BOF = False Then
                'If Trim(rsImpuestosShipTo!CODETAXGRP) = "STD" Then 'validar que sea STD
                If InStr(1, sCODETAXGRP, Trim(rsImpuestosShipTo!CODETAXGRP)) Then
                    Taxable = sGetINI(sINIFile, Trim(rsImpuestosShipTo!CODETAXGRP), "Taxable", "?") 'LeerValorConfig para saber que es taxable
                    If Taxable = "?" Then
                        MsgBox "Configuration file for company '" & sDatabase & "' was not found.taxes" & vbCrLf & _
                               "Please contact technical support.", vbCritical, "Missing Configuration"
                        'End
                    End If
                    If InStr("," & Taxable & ",", "," & Trim(rsImpuestosShipTo!TAXSTTS1) & ",") > 0 Then
                        ImpuestosShipTo = True ' Es taxable puede hacer el calculo
                    Else
                        ImpuestosShipTo = False ' No es taxable, no debe hacer el calculo
                    End If
                Else
                    ImpuestosShipTo = False 'no es STD no debe hacer el calculo
                End If 'sCODETAXGRP
            End If
            rsImpuestosShipTo.Close
        Else
            ImpuestosShipTo = True ' sigue con el proceso si no hay ship to
        End If
        
    Else
        ImpuestosShipTo = False ' No es taxable, no debe hacer el calculo
    End If
    rsCliente.Close
End If
Set rsCliente = Nothing
Set rsImpuestosShipTo = Nothing
End Function



