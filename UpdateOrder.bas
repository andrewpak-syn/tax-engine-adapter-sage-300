Attribute VB_Name = "UpdateOrder"

Sub UpdatePV(Order As String)
Error = False
Dim UserID As String
Dim Password As String
Dim OrgID As String
Dim SessionDate As Date
Dim dbCmp As AccpacDBLink
Dim objSession As AccpacCOMAPI.AccpacSession
Dim objCompany As AccpacCOMAPI.AccpacDBLink

UserID = UserSage
Password = PassSage
OrgID = Gempresa
SessionDate = Date
On Error GoTo ErrorUpdatePV

Dim objSignOn As AccpacSignonManager.AccpacSignonMgr
Set objSession = AccpacCOMAPI.AccpacSession

objSession.Init "", "OE", "OE1100", "70A"
objSession.Open UserID, Password, OrgID, SessionDate, 0, ""

If objSession.IsOpened Then
   Set objCompany = objSession.OpenDBLink(DBLINK_COMPANY, DBLINK_FLG_READWRITE)
   Set dbCmp = objSession.OpenDBLink(DBLINK_COMPANY, DBLINK_FLG_READWRITE)
End If

' TODO: To increase efficiency, comment out any unused DB links.
Dim mDBLinkCmpRW As AccpacCOMAPI.AccpacDBLink
Set mDBLinkCmpRW = OpenDBLink(DBLINK_COMPANY, DBLINK_FLG_READWRITE)

Dim mDBLinkSysRW As AccpacCOMAPI.AccpacDBLink
Set mDBLinkSysRW = OpenDBLink(DBLINK_SYSTEM, DBLINK_FLG_READWRITE)

Dim temp As Boolean
Dim OEORD1header As AccpacCOMAPI.AccpacView
Dim OEORD1headerFields As AccpacCOMAPI.AccpacViewFields
mDBLinkCmpRW.OpenView "OE0520", OEORD1header
Set OEORD1headerFields = OEORD1header.Fields

Dim OEORD1detail1 As AccpacCOMAPI.AccpacView
Dim OEORD1detail1Fields As AccpacCOMAPI.AccpacViewFields
mDBLinkCmpRW.OpenView "OE0500", OEORD1detail1
Set OEORD1detail1Fields = OEORD1detail1.Fields

Dim OEORD1detail2 As AccpacCOMAPI.AccpacView
Dim OEORD1detail2Fields As AccpacCOMAPI.AccpacViewFields
mDBLinkCmpRW.OpenView "OE0740", OEORD1detail2
Set OEORD1detail2Fields = OEORD1detail2.Fields

Dim OEORD1detail3 As AccpacCOMAPI.AccpacView
Dim OEORD1detail3Fields As AccpacCOMAPI.AccpacViewFields
mDBLinkCmpRW.OpenView "OE0180", OEORD1detail3
Set OEORD1detail3Fields = OEORD1detail3.Fields

Dim OEORD1detail4 As AccpacCOMAPI.AccpacView
Dim OEORD1detail4Fields As AccpacCOMAPI.AccpacViewFields
mDBLinkCmpRW.OpenView "OE0526", OEORD1detail4
Set OEORD1detail4Fields = OEORD1detail4.Fields

Dim OEORD1detail5 As AccpacCOMAPI.AccpacView
Dim OEORD1detail5Fields As AccpacCOMAPI.AccpacViewFields
mDBLinkCmpRW.OpenView "OE0522", OEORD1detail5
Set OEORD1detail5Fields = OEORD1detail5.Fields

Dim OEORD1detail6 As AccpacCOMAPI.AccpacView
Dim OEORD1detail6Fields As AccpacCOMAPI.AccpacViewFields
mDBLinkCmpRW.OpenView "OE0508", OEORD1detail6
Set OEORD1detail6Fields = OEORD1detail6.Fields

Dim OEORD1detail7 As AccpacCOMAPI.AccpacView
Dim OEORD1detail7Fields As AccpacCOMAPI.AccpacViewFields
mDBLinkCmpRW.OpenView "OE0507", OEORD1detail7
Set OEORD1detail7Fields = OEORD1detail7.Fields

Dim OEORD1detail8 As AccpacCOMAPI.AccpacView
Dim OEORD1detail8Fields As AccpacCOMAPI.AccpacViewFields
mDBLinkCmpRW.OpenView "OE0501", OEORD1detail8
Set OEORD1detail8Fields = OEORD1detail8.Fields

Dim OEORD1detail9 As AccpacCOMAPI.AccpacView
Dim OEORD1detail9Fields As AccpacCOMAPI.AccpacViewFields
mDBLinkCmpRW.OpenView "OE0502", OEORD1detail9
Set OEORD1detail9Fields = OEORD1detail9.Fields

Dim OEORD1detail10 As AccpacCOMAPI.AccpacView
Dim OEORD1detail10Fields As AccpacCOMAPI.AccpacViewFields
mDBLinkCmpRW.OpenView "OE0504", OEORD1detail10
Set OEORD1detail10Fields = OEORD1detail10.Fields

Dim OEORD1detail11 As AccpacCOMAPI.AccpacView
Dim OEORD1detail11Fields As AccpacCOMAPI.AccpacViewFields
mDBLinkCmpRW.OpenView "OE0506", OEORD1detail11
Set OEORD1detail11Fields = OEORD1detail11.Fields

Dim OEORD1detail12 As AccpacCOMAPI.AccpacView
Dim OEORD1detail12Fields As AccpacCOMAPI.AccpacViewFields
mDBLinkCmpRW.OpenView "OE0503", OEORD1detail12
Set OEORD1detail12Fields = OEORD1detail12.Fields

OEORD1header.Compose Array(OEORD1detail1, Nothing, OEORD1detail3, OEORD1detail2, OEORD1detail4, OEORD1detail5)

OEORD1detail1.Compose Array(OEORD1header, OEORD1detail8, OEORD1detail12, OEORD1detail9, OEORD1detail6, OEORD1detail7)

OEORD1detail2.Compose Array(OEORD1header)

OEORD1detail3.Compose Array(OEORD1header, OEORD1detail1)

OEORD1detail4.Compose Array(OEORD1header)

OEORD1detail5.Compose Array(OEORD1header)

OEORD1detail6.Compose Array(OEORD1detail1)

OEORD1detail7.Compose Array(OEORD1detail1)

OEORD1detail8.Compose Array(OEORD1detail1)

OEORD1detail9.Compose Array(OEORD1detail1, OEORD1detail10, OEORD1detail11)

OEORD1detail10.Compose Array(OEORD1detail9)

OEORD1detail11.Compose Array(OEORD1detail9)

OEORD1detail12.Compose Array(OEORD1detail1)



OEORD1headerFields("DRIVENBYUI").value = "1"                          ' Driven by UI

OEORD1detail1Fields("DRIVENBYUI").value = "1"                         ' Driven by UI
OEORD1header.Cancel
OEORD1header.Cancel
OEORD1header.Init
OEORD1detail2.Browse "", 1

OEORD1detail2.Browse "", -1
OEORD1detail2.Fetch
temp = OEORD1header.Exists

'MsgBox "No Orden " & Order
OEORD1headerFields("ORDNUMBER").value = Order             ' Order Number"

OEORD1header.Order = 1
temp = OEORD1header.Exists
OEORD1header.Read
OEORD1header.Order = 0

OEORD1detail2.Browse "", -1
OEORD1detail2.Fetch
temp = OEORD1header.Exists

'MsgBox "OEORD1headerFields(AUTOTAXCAL).value = 0"

taxAuthority = Trim(OEORD1headerFields("TAUTH1").value)
'MsgBox "taxAuthority " & Trim(OEORD1detail1Fields("TAUTH1").value)
taxClassOriginal = Trim(OEORD1headerFields("TCLASS1").value)
'MsgBox "taxClassOriginal " & Trim(OEORD1detail1Fields("TCLASS1").value)
taxClassFinal = ValidarClaseImpuesto(taxAuthority, taxClassOriginal)
'MsgBox "taxClassFinal " & ValidarClaseImpuesto(taxAuthority, taxClassOriginal)

If OEORD1headerFields("TCLASS1").value <> taxClassFinal Then
    OEORD1headerFields("TCLASS1").value = taxClassFinal                             ' Clase Fiscal 1
End If

'version 1.1
OEORD1headerFields("AUTOTAXCAL").value = "1"                          ' Auto-Tax Calculation Status
OEORD1header.update

'dblBasedeImpuestosPV = OEORD1headerFields("TBASE1").value
dblBasedeImpuestosPV = 0

OEORD1headerFields("AUTOTAXCAL").value = "0"                          ' Auto-Tax Calculation Status
OEORD1header.update
'version 1.1

temp = OEORD1detail1.Exists

    Dim row As Integer
    Dim itemID As String
    Dim seqNo As String
    Dim found As Boolean
    Dim Taxlinea As Variant
    Dim TaxTotal As Variant
    Dim InvoicePreTaxTotal As Variant
    found = False ' Inicializamos la bandera de encontrado en falso
    TaxTotal = CDec(ItemList.lblInvoiceTaxAmt.Caption)
    'MsgBox "TaxTotal " & TaxTotal
    TaxTotal = RoundUpAlways(Format(TaxTotal, "0.00"))
    'MsgBox "TaxTotal Format " & TaxTotal
    InvoicePreTaxTotal = CDec(ItemList.lblInvoicePreTaxTotal.Caption)
    'MsgBox "InvoicePreTaxTotal " & TaxTotal
    InvoicePreTaxTotal = RoundUpAlways(Format(InvoicePreTaxTotal, "0.00"))
    'MsgBox "InvoicePreTaxTotal Format " & TaxTotal
    ' Recorrer todas las filas del DataGrid1 (empezando desde la fila 1 porque la 0 es el encabezado)
    For row = 1 To ItemList.DataGrid1.Rows - 1
        'MsgBox "For ROW 1 to " & ItemList.DataGrid1.Rows - 1
        itemID = ItemList.DataGrid1.TextMatrix(row, 0) ' Suponiendo que ItemID está en la columna 0
        'MsgBox "itemID " & ItemList.DataGrid1.TextMatrix(row, 0)
        If itemID <> "" Then
            seqNo = ItemList.DataGrid1.TextMatrix(row, 6)  ' Suponiendo que Seq No está en la columna 1
            'MsgBox "seqNo " & ItemList.DataGrid1.TextMatrix(row, 6)
            Taxlinea = CDec(ItemList.DataGrid1.TextMatrix(row, 5))
            'MsgBox "Taxlinea " & CDec(ItemList.DataGrid1.TextMatrix(row, 5))
            Taxlinea = RoundUpAlways(Format(Taxlinea, "0.00"))
            'MsgBox "Taxlinea Format " & RoundUpAlways(Format(Taxlinea, "0.00"))
            
            OEORD1detail1Fields("LINENUM").PutWithoutVerification (seqNo)          ' Line Number
            OEORD1detail1.Read
            temp = OEORD1detail1.Exists
            
            ''''''IMPUESTOS
            taxAuthority = Trim(OEORD1detail1Fields("TAUTH1").value)
            'MsgBox "taxAuthority " & Trim(OEORD1detail1Fields("TAUTH1").value)
            taxClassOriginal = Trim(OEORD1detail1Fields("TCLASS1").value)
            'MsgBox "taxClassOriginal " & Trim(OEORD1detail1Fields("TCLASS1").value)
            taxClassFinal = ValidarClaseImpuesto(taxAuthority, taxClassOriginal)
            'MsgBox "taxClassFinal " & ValidarClaseImpuesto(taxAuthority, taxClassOriginal)
            'MsgBox "taxAuthority " & taxAuthority, vbInformation + vbOKOnly, "Update"
            'MsgBox "taxClassOriginal " & taxClassOriginal, vbInformation + vbOKOnly, "Update"
            'MsgBox "taxClassFinal " & taxClassFinal, vbInformation + vbOKOnly, "Update"
            ' Si la clase actual no es válida, se reemplaza
            
            Dim MatrizCategory() As String
            Dim VarCategory As Variant
            
            MatrizCategory = Split(strCategories, ",")
            For Each VarCategory In MatrizCategory
                'MsgBox "Categoría Sage: " & DataSourceDetails.Fields.FieldByName("CATEGORY").value & vbCrLf & "Categoria Variable: " & VarCategory
                If Trim(OEORD1detail1Fields("CATEGORY").value) = VarCategory Then
                    GoTo PasaCategoria
                Else
                    'MsgBox "No pasa Category"
                End If
            Next
            
            If taxClassOriginal <> taxClassFinal Then
                'MsgBox "taxClassOriginal <> taxClassFinal TCLASS1 " & OEORD1detail1Fields("TCLASS1").value, vbInformation + vbOKOnly, "Update"
                'MsgBox "taxClassOriginal <> taxClassFinal  taxClassFinal" & taxClassFinal, vbInformation + vbOKOnly, "Update"
                Debug.Print OEORD1detail1Fields("TCLASS1").value
                'MsgBox "Debug.Print OEORD1detail1Fields(TCLASS1).value " & OEORD1detail1Fields("TCLASS1").value
                OEORD1detail1Fields("TCLASS1").value = taxClassFinal                            ' Clase Fiscal 2}
            End If
PasaCategoria:
            'MsgBox "OEORD1detail1Fields(EXTINVMISC)" & OEORD1detail1Fields("EXTINVMISC").value, vbInformation + vbOKOnly, "Update"
            'MsgBox "OEORD1detail1Fields(INVDISC)" & OEORD1detail1Fields("INVDISC").value, vbInformation + vbOKOnly, "Update"
            temp = OEORD1detail1.Exists
            ''''DOCUMENTOS CON PARTIDAS DE IMPUESTO EN CERO, SE DEBE TOMAR LA BASE DEL PEDIDO COMPLETO Y LA BASE DE CADA PARTIDA
            '''If InvoicePreTaxTotal > 0 Then
                OEORD1detail1Fields("TBASE1").value = (OEORD1detail1Fields("EXTINVMISC").value - OEORD1detail1Fields("INVDISC").value)                     ' Base de Impuesto 1
                dblBasedeImpuestosPV = dblBasedeImpuestosPV + (OEORD1detail1Fields("EXTINVMISC").value - OEORD1detail1Fields("INVDISC").value)                 ' Base de Impuesto 1
                'MsgBox "OEORD1detail1Fields(TBASE1).value " & (OEORD1detail1Fields("EXTINVMISC").value - OEORD1detail1Fields("INVDISC").value)
                temp = OEORD1detail1.Exists
            ''''End If
            OEORD1detail1Fields("TAMOUNT1").value = Taxlinea                     ' Tax Amount 1
            'MsgBox "OEORD1detail1Fields(TAMOUNT1).value " & Taxlinea
            temp = OEORD1detail1.Exists
            temp = OEORD1detail1.Exists
            OEORD1detail1.update
            'MsgBox "UPDATE "
            temp = OEORD1detail1.Exists
            temp = OEORD1detail1.Exists
            temp = OEORD1detail1.Exists

            'found = True
            'Exit For ' Salimos del bucle porque ya encontramos y actualizamos el dato
        End If
    Next row
    
'OEORD1headerFields("TCLASS1").value = "1"                             ' Clase Fiscal 1
''''DOCUMENTOS CON PARTIDAS DE IMPUESTO EN CERO, SE DEBE TOMAR LA BASE DEL PEDIDO COMPLETO Y LA BASE DE CADA PARTIDA
''''OEORD1headerFields("TBASE1").value = InvoicePreTaxTotal                         ' Base de Impuesto 1
OEORD1headerFields("TBASE1").value = dblBasedeImpuestosPV                         ' Base de Impuesto 1
'MsgBox "OEORD1headerFields(TBASE1).value " & InvoicePreTaxTotal
OEORD1headerFields("TAMOUNT1").value = TaxTotal                 ' Total Tax Amount 1
'MsgBox "OEORD1headerFields(TAMOUNT1).value " & TaxTotal
OEORD1headerFields("OECOMMAND").value = "4"                           ' Process O/E Command
'MsgBox "OEORD1headerFields(TAMOUNT1).value = 4"
'MsgBox "on Hold " & OEORD1headerFields("ONHOLD").value
'MsgBox "Autoriza " & OEORD1headerFields("APPROVEBY").value
If OEORD1headerFields("ONHOLD").value Or Trim(OEORD1headerFields("APPROVEBY").value) <> "" Then
    OEORD1headerFields("OECOMMAND").value = "6"                           ' Comando Procesar IO
    'MsgBox "Entra (OECOMMAND).value = 6"
End If
OEORD1header.Process
temp = OEORD1header.Exists
OEORD1header.update
'MsgBox "OEORD1header.update"
OEORD1header.Process

OEORD1headerFields("GOCHKPSHIP").value = "1"                          ' Order Partially Shipped

OEORD1header.Process
temp = OEORD1header.Exists
OEORD1header.update
OEORD1header.Order = 1
OEORD1header.Read
OEORD1header.Order = 0
OEORD1detail1Fields("LINENUM").PutWithoutVerification ("32")          ' Line Number

OEORD1detail1Fields("LINENUM").PutWithoutVerification ("-32767")      ' Line Number

OEORD1detail1.Browse "", 1
OEORD1detail1.Fetch
OEORD1detail9Fields("PRNCOMPNUM").PutWithoutVerification ("-2147483647")   ' Parent Component Number

OEORD1detail9Fields("COMPNUM").PutWithoutVerification ("-2147483647")   ' Component Number

OEORD1detail9.Browse "", 1
OEORD1detail9.Fetch
OEORD1detail3Fields("UNIQUIFIER").PutWithoutVerification ("-32767")   ' Uniquifier
OEORD1detail3.Browse "", 1
OEORD1detail3.Fetch
OEORD1detail2Fields("PAYMENT").PutWithoutVerification ("-32767")      ' Payment Number
OEORD1detail2.Browse "", -1
OEORD1detail2.Fetch
OEORD1detail2.Browse "", 1

OEORD1detail2Fields("PAYMENT").PutWithoutVerification ("-32767")      ' Payment Number

OEORD1detail2.Browse "", -1
OEORD1detail2.Fetch
temp = OEORD1header.Exists

OEORD1header.Order = 1
OEORD1header.Browse "", 0
OEORD1header.Fetch
OEORD1header.Fetch
OEORD1header.Order = 0
OEORD1detail1Fields("LINENUM").PutWithoutVerification ("-32767")      ' Nº de Línea
OEORD1detail1.Browse "", 1
OEORD1detail1.Fetch
OEORD1detail9Fields("PRNCOMPNUM").PutWithoutVerification ("-2147483647")   ' Número Componente de Nivel Super

OEORD1detail9Fields("COMPNUM").PutWithoutVerification ("-2147483647")   ' Número Componente

OEORD1detail9.Browse "", 1
OEORD1detail9.Fetch
OEORD1detail3Fields("UNIQUIFIER").PutWithoutVerification ("-32767")   ' Número Singular
OEORD1detail3.Browse "", 1
OEORD1detail3.Fetch
OEORD1detail2Fields("PAYMENT").PutWithoutVerification ("-32767")      ' N° de Pago
OEORD1detail2.Browse "", -1
OEORD1detail2.Fetch
OEORD1detail2.Browse "", 1

OEORD1detail2Fields("PAYMENT").PutWithoutVerification ("-32767")      ' N° de Pago

OEORD1detail2.Browse "", -1
OEORD1detail2.Fetch
temp = OEORD1header.Exists
OEORD1header.Order = 1
OEORD1header.Browse "", 1
OEORD1header.Fetch
OEORD1header.Fetch
OEORD1header.Order = 0
OEORD1detail1Fields("LINENUM").PutWithoutVerification ("-32767")      ' Nº de Línea
OEORD1detail1.Browse "", 1
OEORD1detail1.Fetch
OEORD1detail9Fields("PRNCOMPNUM").PutWithoutVerification ("-2147483647")   ' Número Componente de Nivel Super

OEORD1detail9Fields("COMPNUM").PutWithoutVerification ("-2147483647")   ' Número Componente

OEORD1detail9.Browse "", 1
OEORD1detail9.Fetch
OEORD1detail3Fields("UNIQUIFIER").PutWithoutVerification ("-32767")   ' Número Singular
OEORD1detail3.Browse "", 1
OEORD1detail3.Fetch
OEORD1detail2Fields("PAYMENT").PutWithoutVerification ("-32767")      ' N° de Pago
OEORD1detail2.Browse "", -1
OEORD1detail2.Fetch
OEORD1detail2.Browse "", 1

OEORD1detail2Fields("PAYMENT").PutWithoutVerification ("-32767")      ' N° de Pago

OEORD1detail2.Browse "", -1
OEORD1detail2.Fetch
temp = OEORD1header.Exists

'MsgBox "If Error "
If Error = False Then
    'SE MANDA TRUE DESDE EL PRINCIPIO
    'Call frmOE1100.GenerateJSON(True)
    'MsgBox "Call frmOE1100.GenerateJSON(True)"
    bitacora = Rbitacora & "UpdateTaxes.txt"
    Set v1 = CreateObject("Scripting.FileSystemObject")
    Set v2 = v1.OpenTextFile(bitacora, 8, True)
    v2.WriteLine "Update Taxes" & "  " & Order & "  " & Date & "  " & Time & "  " & UsuariO & "  " & filePath
    v2.Close
    'MsgBox "The process has been completed successfully. Please refresh the screen to verify the updated tax information.", vbInformation + vbOKOnly, "Update"
    
    Debug.Print "ORDUNIQ " & OEORD1headerFields("ORDUNIQ").value
    dblOrdUniq = OEORD1headerFields("ORDUNIQ").value
    Debug.Print "ORDNUMBER " & OEORD1headerFields("ORDNUMBER").value
    sOrdNumber = OEORD1headerFields("ORDNUMBER").value
    Debug.Print "ORDDATE " & OEORD1headerFields("ORDDATE").value
    dblOrdDate = Year(OEORD1headerFields("ORDDATE").value) _
                 & IIf(Month(OEORD1headerFields("ORDDATE").value) < 10, "0" & Month(OEORD1headerFields("ORDDATE").value), Month(OEORD1headerFields("ORDDATE").value)) _
                 & IIf(Day(OEORD1headerFields("ORDDATE").value) < 10, "0" & Day(OEORD1headerFields("ORDDATE").value), Day(OEORD1headerFields("ORDDATE").value))
    Debug.Print "LOCATION_H " & OEORD1headerFields("LOCATION").value
    sLocation = OEORD1headerFields("LOCATION").value
    Debug.Print "LOCATION_D " & OEORD1detail1Fields("LOCATION").value
    If Trim(sLocation) = "" Then sLocation = OEORD1detail1Fields("LOCATION").value
    Debug.Print "AUDTDATE " & Year(Date) & IIf(Month(Date) < 10, "0" & Month(Date), Month(Date)) & IIf(Day(Date) < 10, "0" & Day(Date), Day(Date)) 'OEORD1headerFields("AUDTDATE").value
    sAUDTDate = Year(Date) & IIf(Month(Date) < 10, "0" & Month(Date), Month(Date)) & IIf(Day(Date) < 10, "0" & Day(Date), Day(Date))
    Debug.Print "AUDTTIME " & IIf(Hour(Time) < 10, "0" & Hour(Time), Hour(Time)) & IIf(Minute(Time) < 10, "0" & Minute(Time), Minute(Time)) & IIf(Second(Time) < 10, "0" & Second(Time), Second(Time)) 'OEORD1headerFields("AUDTTIME").value
    sAUDTTime = IIf(Hour(Time) < 10, "0" & Hour(Time), Hour(Time)) & IIf(Minute(Time) < 10, "0" & Minute(Time), Minute(Time)) & IIf(Second(Time) < 10, "0" & Second(Time), Second(Time))
    Debug.Print "AUDTUSER " & UsuariO 'OEORD1headerFields("AUDTUSER").value
    sAUDTUser = UsuariO
    
    ssql2 = "INSERT INTO [dbo].[ORDTAX] ([ORDUNIQ],[ORDNUMBER],[ORDDATE],[LOCATION],[AUDTDATE],[AUDTTIME]"
    ssql2 = ssql2 & ",[AUDTUSER],[CALCULATED],[STATUS],[DESCRIPTION])"
    ssql2 = ssql2 & "Values"
    ssql2 = ssql2 & "(" & dblOrdUniq & ",'" & sOrdNumber & "'," & dblOrdDate & ",'" & sLocation & "'," & sAUDTDate & "," & sAUDTTime
    ssql2 = ssql2 & ",'" & sAUDTUser & "',1,1,'OK')"
    Debug.Print ssql2
    cnDB.Execute ssql2
    '''MsgBox "The process has been completed successfully.", vbInformation + vbOKOnly, "Tax calculation"
Else
    
    Debug.Print "ORDUNIQ " & OEORD1headerFields("ORDUNIQ").value
    dblOrdUniq = OEORD1headerFields("ORDUNIQ").value
    Debug.Print "ORDNUMBER " & OEORD1headerFields("ORDNUMBER").value
    sOrdNumber = OEORD1headerFields("ORDNUMBER").value
    Debug.Print "ORDDATE " & OEORD1headerFields("ORDDATE").value
    dblOrdDate = Year(OEORD1headerFields("ORDDATE").value) _
                 & IIf(Month(OEORD1headerFields("ORDDATE").value) < 10, "0" & Month(OEORD1headerFields("ORDDATE").value), Month(OEORD1headerFields("ORDDATE").value)) _
                 & IIf(Day(OEORD1headerFields("ORDDATE").value) < 10, "0" & Day(OEORD1headerFields("ORDDATE").value), Day(OEORD1headerFields("ORDDATE").value))
    Debug.Print "LOCATION_H " & OEORD1headerFields("LOCATION").value
    sLocation = OEORD1headerFields("LOCATION").value
    Debug.Print "LOCATION_D " & OEORD1detail1Fields("LOCATION").value
    If Trim(sLocation) = "" Then sLocation = OEORD1detail1Fields("LOCATION").value
    Debug.Print "AUDTDATE " & Year(Date) & IIf(Month(Date) < 10, "0" & Month(Date), Month(Date)) & IIf(Day(Date) < 10, "0" & Day(Date), Day(Date)) 'OEORD1headerFields("AUDTDATE").value
    sAUDTDate = Year(Date) & IIf(Month(Date) < 10, "0" & Month(Date), Month(Date)) & IIf(Day(Date) < 10, "0" & Day(Date), Day(Date))
    Debug.Print "AUDTTIME " & IIf(Hour(Time) < 10, "0" & Hour(Time), Hour(Time)) & IIf(Minute(Time) < 10, "0" & Minute(Time), Minute(Time)) & IIf(Second(Time) < 10, "0" & Second(Time), Second(Time)) 'OEORD1headerFields("AUDTTIME").value
    sAUDTTime = IIf(Hour(Time) < 10, "0" & Hour(Time), Hour(Time)) & IIf(Minute(Time) < 10, "0" & Minute(Time), Minute(Time)) & IIf(Second(Time) < 10, "0" & Second(Time), Second(Time))
    Debug.Print "AUDTUSER " & UsuariO 'OEORD1headerFields("AUDTUSER").value
    sAUDTUser = UsuariO
    
    ssql2 = "INSERT INTO [dbo].[ORDTAX] ([ORDUNIQ],[ORDNUMBER],[ORDDATE],[LOCATION],[AUDTDATE],[AUDTTIME]"
    ssql2 = ssql2 & ",[AUDTUSER],[CALCULATED],[STATUS],[DESCRIPTION])"
    ssql2 = ssql2 & "Values"
    ssql2 = ssql2 & "(" & dblOrdUniq & ",'" & sOrdNumber & "'," & dblOrdDate & ",'" & sLocation & "'," & sAUDTDate & "," & sAUDTTime
    ssql2 = ssql2 & ",'" & sAUDTUser & "',0,2,'ERROR')"
    
    MsgBox "Process failed. The order wasn't updated, and taxes weren't sent to the API.", vbCritical + vbOKOnly, "Update Error Taxes"
End If
Exit Sub

ErrorUpdatePV:
    Error = True
    'MsgBox "Error = True"
    Dim lCount As Long
    Dim lIndex As Long
      
    bitacora = Rbitacora & "logTaxesUpdate.txt"
    Set v1 = CreateObject("Scripting.FileSystemObject")
    Set v2 = v1.OpenTextFile(bitacora, 8, True)
    
    v2.WriteLine "************************************************************************************************"
    v2.WriteLine "error updating taxes" & "  " & Date & "  " & Time & "  " & UsuariO & "  " & Order
    If Errors Is Nothing Then
        v2.WriteLine "No. Error: " & Err.Number & ".  Descripcion: " & Err.Description
        MsgBox Err.Description
    Else
        lCount = Errors.Count
    
        If lCount = 0 Then
            v2.WriteLine "No. Error: " & Err.Number & ".  Descripcion: " & Err.Description
            MsgBox Err.Description
        Else
            For lIndex = 0 To lCount - 1
                v2.WriteLine "No. Error: " & Err.Number & ".  Descripcion: " & Errors.Item(lIndex)  'Err.Description
                MsgBox Errors.Item(lIndex)
            Next
            Errors.Clear
        End If
    End If
    v2.WriteLine "************************************************************************************************"
    v2.Close
    Resume Next

End Sub

Public Function RoundUpAlways(ByVal value As Double, Optional ByVal decimals As Integer = 2) As Double
    Dim factor As Double
    factor = 10 ^ decimals
    
    ' Multiplica, suma 0.5 para redondear hacia arriba siempre, y luego divide
    RoundUpAlways = Int(value * factor + 0.5) / factor
End Function

Function ValidarClaseImpuesto(autoridad As String, claseActual As String) As String
    Dim clasesValidas As String
    Dim reemplazo As String
    sINIFile = App.path & "\" & sDatabase & ".ini"
    clasesValidas = sGetINI(sINIFile, autoridad, "ValidTaxClasses", "?") 'LeerValorConfig(autoridad, "ValidTaxClasses")
    reemplazo = sGetINI(sINIFile, autoridad, "Taxable", "?") 'LeerValorConfig(autoridad, "ReplaceWith")
    If clasesValidas = "?" Then
        MsgBox "Configuration file for company '" & sDatabase & "' was not found.taxes" & vbCrLf & _
               "Please contact technical support.", vbCritical, "Missing Configuration"
        'End
    End If
    If reemplazo = "?" Then
        MsgBox "Configuration file for company '" & sDatabase & "' was not found taxes." & vbCrLf & _
               "Please contact technical support.", vbCritical, "Missing Configuration"
        'End
    End If
    If InStr("," & clasesValidas & ",", "," & claseActual & ",") > 0 Then
        ValidarClaseImpuesto = claseActual ' Ya es válida
    Else
        ValidarClaseImpuesto = reemplazo ' No válida ? se cambia
    End If
End Function

Sub UpdatePV_NoTax(Order As String)
Error = False
Dim UserID As String
Dim Password As String
Dim OrgID As String
Dim SessionDate As Date
Dim dbCmp As AccpacDBLink
Dim objSession As AccpacCOMAPI.AccpacSession
Dim objCompany As AccpacCOMAPI.AccpacDBLink

UserID = UserSage '"test"
Password = PassSage '"test1"
OrgID = Gempresa '"geodat"
SessionDate = Date
On Error GoTo ErrorUpdatePV

Dim objSignOn As AccpacSignonManager.AccpacSignonMgr
Set objSession = AccpacCOMAPI.AccpacSession

objSession.Init "", "OE", "OE1100", "70A"
objSession.Open UserID, Password, OrgID, SessionDate, 0, ""

If objSession.IsOpened Then
   Set objCompany = objSession.OpenDBLink(DBLINK_COMPANY, DBLINK_FLG_READWRITE)
   Set dbCmp = objSession.OpenDBLink(DBLINK_COMPANY, DBLINK_FLG_READWRITE)
End If


' TODO: To increase efficiency, comment out any unused DB links.
Dim mDBLinkCmpRW As AccpacCOMAPI.AccpacDBLink
Set mDBLinkCmpRW = OpenDBLink(DBLINK_COMPANY, DBLINK_FLG_READWRITE)

Dim mDBLinkSysRW As AccpacCOMAPI.AccpacDBLink
Set mDBLinkSysRW = OpenDBLink(DBLINK_SYSTEM, DBLINK_FLG_READWRITE)

Dim temp As Boolean
Dim OEORD1header As AccpacCOMAPI.AccpacView
Dim OEORD1headerFields As AccpacCOMAPI.AccpacViewFields
mDBLinkCmpRW.OpenView "OE0520", OEORD1header
Set OEORD1headerFields = OEORD1header.Fields

Dim OEORD1detail1 As AccpacCOMAPI.AccpacView
Dim OEORD1detail1Fields As AccpacCOMAPI.AccpacViewFields
mDBLinkCmpRW.OpenView "OE0500", OEORD1detail1
Set OEORD1detail1Fields = OEORD1detail1.Fields

Dim OEORD1detail2 As AccpacCOMAPI.AccpacView
Dim OEORD1detail2Fields As AccpacCOMAPI.AccpacViewFields
mDBLinkCmpRW.OpenView "OE0740", OEORD1detail2
Set OEORD1detail2Fields = OEORD1detail2.Fields

Dim OEORD1detail3 As AccpacCOMAPI.AccpacView
Dim OEORD1detail3Fields As AccpacCOMAPI.AccpacViewFields
mDBLinkCmpRW.OpenView "OE0180", OEORD1detail3
Set OEORD1detail3Fields = OEORD1detail3.Fields

Dim OEORD1detail4 As AccpacCOMAPI.AccpacView
Dim OEORD1detail4Fields As AccpacCOMAPI.AccpacViewFields
mDBLinkCmpRW.OpenView "OE0526", OEORD1detail4
Set OEORD1detail4Fields = OEORD1detail4.Fields

Dim OEORD1detail5 As AccpacCOMAPI.AccpacView
Dim OEORD1detail5Fields As AccpacCOMAPI.AccpacViewFields
mDBLinkCmpRW.OpenView "OE0522", OEORD1detail5
Set OEORD1detail5Fields = OEORD1detail5.Fields

Dim OEORD1detail6 As AccpacCOMAPI.AccpacView
Dim OEORD1detail6Fields As AccpacCOMAPI.AccpacViewFields
mDBLinkCmpRW.OpenView "OE0508", OEORD1detail6
Set OEORD1detail6Fields = OEORD1detail6.Fields

Dim OEORD1detail7 As AccpacCOMAPI.AccpacView
Dim OEORD1detail7Fields As AccpacCOMAPI.AccpacViewFields
mDBLinkCmpRW.OpenView "OE0507", OEORD1detail7
Set OEORD1detail7Fields = OEORD1detail7.Fields

Dim OEORD1detail8 As AccpacCOMAPI.AccpacView
Dim OEORD1detail8Fields As AccpacCOMAPI.AccpacViewFields
mDBLinkCmpRW.OpenView "OE0501", OEORD1detail8
Set OEORD1detail8Fields = OEORD1detail8.Fields

Dim OEORD1detail9 As AccpacCOMAPI.AccpacView
Dim OEORD1detail9Fields As AccpacCOMAPI.AccpacViewFields
mDBLinkCmpRW.OpenView "OE0502", OEORD1detail9
Set OEORD1detail9Fields = OEORD1detail9.Fields

Dim OEORD1detail10 As AccpacCOMAPI.AccpacView
Dim OEORD1detail10Fields As AccpacCOMAPI.AccpacViewFields
mDBLinkCmpRW.OpenView "OE0504", OEORD1detail10
Set OEORD1detail10Fields = OEORD1detail10.Fields

Dim OEORD1detail11 As AccpacCOMAPI.AccpacView
Dim OEORD1detail11Fields As AccpacCOMAPI.AccpacViewFields
mDBLinkCmpRW.OpenView "OE0506", OEORD1detail11
Set OEORD1detail11Fields = OEORD1detail11.Fields

Dim OEORD1detail12 As AccpacCOMAPI.AccpacView
Dim OEORD1detail12Fields As AccpacCOMAPI.AccpacViewFields
mDBLinkCmpRW.OpenView "OE0503", OEORD1detail12
Set OEORD1detail12Fields = OEORD1detail12.Fields

OEORD1header.Compose Array(OEORD1detail1, Nothing, OEORD1detail3, OEORD1detail2, OEORD1detail4, OEORD1detail5)

OEORD1detail1.Compose Array(OEORD1header, OEORD1detail8, OEORD1detail12, OEORD1detail9, OEORD1detail6, OEORD1detail7)

OEORD1detail2.Compose Array(OEORD1header)

OEORD1detail3.Compose Array(OEORD1header, OEORD1detail1)

OEORD1detail4.Compose Array(OEORD1header)

OEORD1detail5.Compose Array(OEORD1header)

OEORD1detail6.Compose Array(OEORD1detail1)

OEORD1detail7.Compose Array(OEORD1detail1)

OEORD1detail8.Compose Array(OEORD1detail1)

OEORD1detail9.Compose Array(OEORD1detail1, OEORD1detail10, OEORD1detail11)

OEORD1detail10.Compose Array(OEORD1detail9)

OEORD1detail11.Compose Array(OEORD1detail9)

OEORD1detail12.Compose Array(OEORD1detail1)



OEORD1headerFields("DRIVENBYUI").value = "1"                          ' Driven by UI

OEORD1detail1Fields("DRIVENBYUI").value = "1"                         ' Driven by UI
OEORD1header.Cancel
OEORD1header.Cancel
OEORD1header.Init
OEORD1detail2.Browse "", 1

'OEORD1detail2Fields("PAYMENT").PutWithoutVerification ("-32767")      ' Payment Number

OEORD1detail2.Browse "", -1
OEORD1detail2.Fetch
temp = OEORD1header.Exists

'MsgBox "No Orden " & Order

OEORD1headerFields("ORDNUMBER").value = Order             ' Order Number"

OEORD1header.Order = 1
temp = OEORD1header.Exists
OEORD1header.Read
OEORD1header.Order = 0

OEORD1detail2.Browse "", -1
OEORD1detail2.Fetch
temp = OEORD1header.Exists

'MsgBox "OEORD1headerFields(AUTOTAXCAL).value = 0"

If OEORD1headerFields("TCLASS1").value <> ImpuestosCliente(OEORD1headerFields("CUSTOMER").value, OEORD1headerFields("SHIPTO").value, OEORD1headerFields("TAXGROUP").value) Then
    OEORD1headerFields("TCLASS1").value = ImpuestosCliente(OEORD1headerFields("CUSTOMER").value, OEORD1headerFields("SHIPTO").value, OEORD1headerFields("TAXGROUP").value)                             ' Clase Fiscal 1
End If

'version 1.1
OEORD1headerFields("AUTOTAXCAL").value = "1"                          ' Auto-Tax Calculation Status
OEORD1header.update

'dblBasedeImpuestosPV = OEORD1headerFields("TBASE1").value
dblBasedeImpuestosPV = 0

'OEORD1headerFields("AUTOTAXCAL").value = "0"                          ' Auto-Tax Calculation Status
'OEORD1header.update
'version 1.1

temp = OEORD1detail1.Exists

    Dim row As Integer
    Dim itemID As String
    Dim seqNo As String
    Dim found As Boolean
    Dim Taxlinea As Variant
    Dim TaxTotal As Variant
    Dim InvoicePreTaxTotal As Variant
    found = False ' Inicializamos la bandera de encontrado en falso
    TaxTotal = 0 'CDec(ItemList.lblInvoiceTaxAmt.Caption)
    InvoicePreTaxTotal = 0 ' CDec(ItemList.lblInvoicePreTaxTotal.Caption)
    OEORD1detail1.GoTop
    Do
            Taxlinea = 0 'CDec(ItemList.DataGrid1.TextMatrix(row, 5))
            
            OEORD1detail1Fields("TCLASS1").value = 1 'taxClassFinal                            ' Clase Fiscal 1
            'MsgBox "OEORD1detail1Fields(EXTINVMISC)" & OEORD1detail1Fields("EXTINVMISC").value, vbInformation + vbOKOnly, "Update"
            'MsgBox "OEORD1detail1Fields(INVDISC)" & OEORD1detail1Fields("INVDISC").value, vbInformation + vbOKOnly, "Update"
            temp = OEORD1detail1.Exists
            ''''DOCUMENTOS CON PARTIDAS DE IMPUESTO EN CERO, SE DEBE TOMAR LA BASE DEL PEDIDO COMPLETO Y LA BASE DE CADA PARTIDA
            '''If InvoicePreTaxTotal > 0 Then
            OEORD1detail1Fields("TBASE1").value = 0 '(OEORD1detail1Fields("EXTINVMISC").value - OEORD1detail1Fields("INVDISC").value)                     ' Base de Impuesto 1
            dblBasedeImpuestosPV = 0 'dblBasedeImpuestosPV + (OEORD1detail1Fields("EXTINVMISC").value - OEORD1detail1Fields("INVDISC").value)                 ' Base de Impuesto 1
            'MsgBox "OEORD1detail1Fields(TBASE1).value " & (OEORD1detail1Fields("EXTINVMISC").value - OEORD1detail1Fields("INVDISC").value)
            temp = OEORD1detail1.Exists
            ''''End If
            OEORD1detail1Fields("TAMOUNT1").value = Taxlinea                     ' Tax Amount 1
            'MsgBox "OEORD1detail1Fields(TAMOUNT1).value " & Taxlinea
            temp = OEORD1detail1.Exists
            temp = OEORD1detail1.Exists
            OEORD1detail1.update
            'MsgBox "UPDATE "
            temp = OEORD1detail1.Exists
            temp = OEORD1detail1.Exists
            temp = OEORD1detail1.Exists

            'found = True
            'Exit For ' Salimos del bucle porque ya encontramos y actualizamos el dato
    Loop While OEORD1detail1.GoNext
    
'OEORD1headerFields("TBASE1").value = dblBasedeImpuestosPV                         ' Base de Impuesto 1
'MsgBox "OEORD1headerFields(TBASE1).value " & InvoicePreTaxTotal
'OEORD1headerFields("TAMOUNT1").value = TaxTotal                 ' Total Tax Amount 1
'MsgBox "OEORD1headerFields(TAMOUNT1).value " & TaxTotal
OEORD1headerFields("OECOMMAND").value = "4"                           ' Process O/E Command
'MsgBox "OEORD1headerFields(TAMOUNT1).value = 4"

If OEORD1headerFields("ONHOLD").value Then
    OEORD1headerFields("OECOMMAND").value = "6"                           ' Comando Procesar IO
End If
OEORD1header.Process
temp = OEORD1header.Exists
OEORD1header.update
'MsgBox "OEORD1header.update"
OEORD1header.Process

OEORD1headerFields("GOCHKPSHIP").value = "1"                          ' Order Partially Shipped

OEORD1header.Process
temp = OEORD1header.Exists
OEORD1header.update
OEORD1header.Order = 1
OEORD1header.Read
OEORD1header.Order = 0
OEORD1detail1Fields("LINENUM").PutWithoutVerification ("32")          ' Line Number

OEORD1detail1Fields("LINENUM").PutWithoutVerification ("-32767")      ' Line Number

OEORD1detail1.Browse "", 1
OEORD1detail1.Fetch
OEORD1detail9Fields("PRNCOMPNUM").PutWithoutVerification ("-2147483647")   ' Parent Component Number

OEORD1detail9Fields("COMPNUM").PutWithoutVerification ("-2147483647")   ' Component Number

OEORD1detail9.Browse "", 1
OEORD1detail9.Fetch
OEORD1detail3Fields("UNIQUIFIER").PutWithoutVerification ("-32767")   ' Uniquifier
OEORD1detail3.Browse "", 1
OEORD1detail3.Fetch
OEORD1detail2Fields("PAYMENT").PutWithoutVerification ("-32767")      ' Payment Number
OEORD1detail2.Browse "", -1
OEORD1detail2.Fetch
OEORD1detail2.Browse "", 1

OEORD1detail2Fields("PAYMENT").PutWithoutVerification ("-32767")      ' Payment Number

OEORD1detail2.Browse "", -1
OEORD1detail2.Fetch
temp = OEORD1header.Exists

OEORD1header.Order = 1
OEORD1header.Browse "", 0
OEORD1header.Fetch
OEORD1header.Fetch
OEORD1header.Order = 0
OEORD1detail1Fields("LINENUM").PutWithoutVerification ("-32767")      ' Nº de Línea
OEORD1detail1.Browse "", 1
OEORD1detail1.Fetch
OEORD1detail9Fields("PRNCOMPNUM").PutWithoutVerification ("-2147483647")   ' Número Componente de Nivel Super

OEORD1detail9Fields("COMPNUM").PutWithoutVerification ("-2147483647")   ' Número Componente

OEORD1detail9.Browse "", 1
OEORD1detail9.Fetch
OEORD1detail3Fields("UNIQUIFIER").PutWithoutVerification ("-32767")   ' Número Singular
OEORD1detail3.Browse "", 1
OEORD1detail3.Fetch
OEORD1detail2Fields("PAYMENT").PutWithoutVerification ("-32767")      ' N° de Pago
OEORD1detail2.Browse "", -1
OEORD1detail2.Fetch
OEORD1detail2.Browse "", 1

OEORD1detail2Fields("PAYMENT").PutWithoutVerification ("-32767")      ' N° de Pago

OEORD1detail2.Browse "", -1
OEORD1detail2.Fetch
temp = OEORD1header.Exists
OEORD1header.Order = 1
OEORD1header.Browse "", 1
OEORD1header.Fetch
OEORD1header.Fetch
OEORD1header.Order = 0
OEORD1detail1Fields("LINENUM").PutWithoutVerification ("-32767")      ' Nº de Línea
OEORD1detail1.Browse "", 1
OEORD1detail1.Fetch
OEORD1detail9Fields("PRNCOMPNUM").PutWithoutVerification ("-2147483647")   ' Número Componente de Nivel Super

OEORD1detail9Fields("COMPNUM").PutWithoutVerification ("-2147483647")   ' Número Componente

OEORD1detail9.Browse "", 1
OEORD1detail9.Fetch
OEORD1detail3Fields("UNIQUIFIER").PutWithoutVerification ("-32767")   ' Número Singular
OEORD1detail3.Browse "", 1
OEORD1detail3.Fetch
OEORD1detail2Fields("PAYMENT").PutWithoutVerification ("-32767")      ' N° de Pago
OEORD1detail2.Browse "", -1
OEORD1detail2.Fetch
OEORD1detail2.Browse "", 1

OEORD1detail2Fields("PAYMENT").PutWithoutVerification ("-32767")      ' N° de Pago

OEORD1detail2.Browse "", -1
OEORD1detail2.Fetch
temp = OEORD1header.Exists

Exit Sub

ErrorUpdatePV:
    Error = True
    'MsgBox "Error = True"
    Dim lCount As Long
    Dim lIndex As Long
      
    bitacora = Rbitacora & "logTaxesUpdate.txt"
    Set v1 = CreateObject("Scripting.FileSystemObject")
    Set v2 = v1.OpenTextFile(bitacora, 8, True)
    
    v2.WriteLine "************************************************************************************************"
    v2.WriteLine "error updating taxes" & "  " & Date & "  " & Time & "  " & UsuariO & "  " & Order
    If Errors Is Nothing Then
        v2.WriteLine "No. Error: " & Err.Number & ".  Descripcion: " & Err.Description
        MsgBox Err.Description
    Else
        lCount = Errors.Count
    
        If lCount = 0 Then
            v2.WriteLine "No. Error: " & Err.Number & ".  Descripcion: " & Err.Description
            MsgBox Err.Description
        Else
            For lIndex = 0 To lCount - 1
                v2.WriteLine "No. Error: " & Err.Number & ".  Descripcion: " & Errors.Item(lIndex)  'Err.Description
                MsgBox Errors.Item(lIndex)
            Next
            Errors.Clear
        End If
    End If
    v2.WriteLine "************************************************************************************************"
    v2.Close
    Resume Next

End Sub

Public Function ImpuestosCliente(IDCliente As String, IDEnviarA As String, sCOodeaxGrp As String) As Integer
Dim ssql As String
Dim rsTaxes As Recordset
Set rsTaxes = New Recordset

ssql = "select IDCUST,IDCUSTSHPT,CODETAXGRP,TAXSTTS1 from ARCSP WHERE IDCUST='" & IDCliente & "' AND IDCUSTSHPT='" & IDEnviarA & "'"
rsTaxes.Open ssql, cnDB, adOpenForwardOnly, adLockReadOnly
If rsTaxes.EOF = False And rsTaxes.BOF = False Then
    If Trim(rsTaxes!CODETAXGRP) = Trim(sCOodeaxGrp) Then
        ImpuestosCliente = Trim(rsTaxes!TAXSTTS1)
    Else
        'IMPUESTO DEFAULT UNO
        ImpuestosCliente = 1
    End If
Else
    rsTaxes.Close
    
    ssql = "select IDCUST,CODETAXGRP,TAXSTTS1 from ARCUS where IDCUST='" & IDCliente & "'"
    rsTaxes.Open ssql, cnDB, adOpenForwardOnly, adLockReadOnly
    If rsTaxes.EOF = False And rsTaxes.BOF = False Then
        If Trim(rsTaxes!CODETAXGRP) = Trim(sCOodeaxGrp) Then
            ImpuestosCliente = Trim(rsTaxes!TAXSTTS1)
        Else
            'IMPUESTO DEFAULT UNO
            ImpuestosCliente = 1
        End If
    Else
        'IMPUESTO DEFAULT UNO
        ImpuestosCliente = 1
    End If
End If
rsTaxes.Close
Set rsTaxes = Nothing
End Function


