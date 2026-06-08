
Option Explicit

' ==========================================================
' Project: Invoice Attestation Automation Macro
' Author: Rubén Losada
' Description:
'   Generates invoice documents from Excel data and prepares
'   email drafts with attachments.
' Compatible with: Excel 2016
' ==========================================================

' ================== CONFIGURATION ==================
Private Const BASE_PATH As String = "C:\Example\MacroProject\"
Private Const RUTA_PLANTILLAS As String = BASE_PATH & "templates\"
Private Const RUTA_GUARDAR As String = BASE_PATH & "output\"

Private Const RUTA_EXCEL_APOYO As String = BASE_PATH & "Contacts.xlsx"
Private Const HOJA_EXCEL_APOYO As String = "Sheet1"
Private Const ENCABEZADO_BASE As String = "Base"
Private Const ENCABEZADO_EMAIL As String = "Email"

Private Const COL_BASE As Long = 10

Private Const ASUNTO_PLANTILLA As String = "Payment attestations – {Base}"

Private Const CUERPO_PLANTILLA As String = _
"Hello,<br><br>" & _
"Please find attached payment attestations requested by our client.<br><br>" & _
"We kindly ask you to return the completed and signed documents.<br><br>" & _
"<b>Please include our team in your reply.</b><br><br>" & _
"Best regards,<br>"

Private Const REQUIERE_OUTLOOK_CLASICO As Boolean = True
Private Const CC_FIJOS As String = "team@example.com"

Private Const RUTA_FICHERO_CONTROL As String = "C:\Example\Control\Control.xlsx"
Private Const HOJA_CONTROL As String = "data"
Private Const COL_FECHA_ENVIO As Long = 12

' ================== MAIN ==================
Public Sub GenerarDocumentosYEmails()

    Dim wordApp As Object, wordDoc As Object
    Dim ws As Worksheet
    Dim i As Long, lastRow As Long
    
    Dim base As String, baseClean As String
    Dim nombreArchivoPdf As String
    
    Dim mapAdjuntos As Object
    Dim setPDF As Object
    
    Set mapAdjuntos = CreateObject("Scripting.Dictionary")
    Set setPDF = CreateObject("Scripting.Dictionary")
    
    On Error GoTo ErrHandler
    
    Application.ScreenUpdating = False
    
    Set ws = ActiveSheet
    lastRow = ws.Cells(ws.Rows.Count, COL_BASE).End(xlUp).Row
    
    Set wordApp = CreateObject("Word.Application")
    wordApp.Visible = False
    
    For i = 2 To lastRow
        
        base = Nz(ws.Cells(i, COL_BASE).Value)
        baseClean = CleanBase(base)
        
        If baseClean = "" Then GoTo NextRow
        
        nombreArchivoPdf = RUTA_GUARDAR & SafeFileName(baseClean) & ".pdf"
        
        If setPDF.Exists(LCase(nombreArchivoPdf)) Then GoTo NextRow
        
        Set wordDoc = wordApp.Documents.Add
        
        ReemplazarMarcadorEnWord wordDoc, "Base", baseClean
        
        CleanupDoubleTokens wordDoc
        
        wordDoc.ExportAsFixedFormat nombreArchivoPdf, 17
        
        wordDoc.Close False
        Set wordDoc = Nothing
        
        setPDF.Add LCase(nombreArchivoPdf), True
        AddToDictList mapAdjuntos, baseClean, nombreArchivoPdf
        
NextRow:
    Next i
    
    CrearBorradores mapAdjuntos
    
    wordApp.Quit
    
    Application.ScreenUpdating = True
    
    MsgBox "Process completed"
    
    Exit Sub
    
ErrHandler:
    MsgBox "Error: " & Err.Description

End Sub

' ================== UTILITIES ==================
Private Function CleanBase(ByVal s As String) As String
    s = Replace(s, vbTab, "")
    s = Replace(s, vbCr, "")
    s = Replace(s, vbLf, "")
    CleanBase = Trim(s)
End Function

Private Function Nz(ByVal v As Variant) As String
    If IsError(v) Or IsNull(v) Then
        Nz = ""
    Else
        Nz = Trim(CStr(v))
    End If
End Function

Public Sub ReemplazarMarcadorEnWord(doc As Object, marcador As String, texto As String)
    With doc.Content.Find
        .Text = "<<" & marcador & ">>"
        .Replacement.Text = texto
        .Wrap = 1
        .Execute Replace:=2
    End With
End Sub

Private Sub CleanupDoubleTokens(ByVal doc As Object)
    With doc.Content.Find
        .Text = "\<\<[!\<\>]\@\>\>"
        .Replacement.Text = ""
        .MatchWildcards = True
        .Execute Replace:=2
    End With
End Sub

Private Function SafeFileName(ByVal s As String) As String
    Dim badChars As Variant, i As Long
    
    badChars = Array("\", "/", ":", "*", "?", """", "<", ">", "|")
    
    For i = LBound(badChars) To UBound(badChars)
        s = Replace(s, badChars(i), "_")
    Next i
    
    SafeFileName = Trim(s)
End Function

Private Sub AddToDictList(ByRef dict As Object, ByVal key As String, ByVal value As String)
    If Not dict.Exists(key) Then dict.Add key, New Collection
    dict(key).Add value
End Sub

' ================== EMAIL ==================
Private Sub CrearBorradores(ByVal mapAdjuntos As Object)

    Dim olApp As Object
    Dim Mail As Object
    Dim baseKey As Variant
    
    Set olApp = CreateObject("Outlook.Application")
    
    For Each baseKey In mapAdjuntos.Keys
        
        Set Mail = olApp.CreateItem(0)
        
        Mail.To = "example@email.com"
        Mail.CC = CC_FIJOS
        Mail.Subject = Replace(ASUNTO_PLANTILLA, "{Base}", baseKey)
        Mail.HTMLBody = CUERPO_PLANTILLA
        
        Dim i As Long
        For i = 1 To mapAdjuntos(baseKey).Count
            Mail.Attachments.Add mapAdjuntos(baseKey)(i)
        Next i
        
        Mail.Save
        
    Next baseKey

End Sub

' ================== CONTROL ==================
Private Sub ActualizarFechaEnvio(ByVal mapEnvios As Object)

    Dim wb As Workbook
    Dim ws As Worksheet
    Dim i As Long, lastRow As Long
    Dim clave As String
    
    If mapEnvios Is Nothing Then Exit Sub
    
    Set wb = Workbooks.Open(RUTA_FICHERO_CONTROL)
    Set ws = wb.Sheets(HOJA_CONTROL)
    
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    
    For i = 2 To lastRow
        
        clave = LCase(ws.Cells(i, 1).Value) & "|" & _
                LCase(ws.Cells(i, 10).Value) & "|" & _
                LCase(ws.Cells(i, 3).Value)
        
        If mapEnvios.Exists(clave) Then
            If ws.Cells(i, COL_FECHA_ENVIO).Value = "" Then
                ws.Cells(i, COL_FECHA_ENVIO).Value = Now
            End If
        End If
        
    Next i
    
    wb.Save
    wb.Close False

End Sub
