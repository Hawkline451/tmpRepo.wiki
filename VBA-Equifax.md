Churn Moroso

	Option Compare Database

	Private Sub Delete_Click()
		DoCmd.RunSQL "DELETE * FROM Churn"
	End Sub

	Private Sub Form_Current()
	End Sub

	Private Sub Populate_Click()
		DoCmd.OpenQuery "Append", , acReadOnly
		Call Looping
		Call Looping_Op
		DoCmd.OpenTable "Churn", , acReadOnly
	End Sub

	Private Sub View_Click()
		DoCmd.OpenQuery "Churn Query", , acReadOnly
		DoCmd.OpenQuery "Total Mensual", , acReadOnly
		DoCmd.OpenQuery "Churn_Resumen", , acReadOnly
	End Sub

	Option Compare Database
	Option Explicit
	 
	' ***************************************************************
	' * Class: Form_ProgressBar *
	' * Popup progress bar *
	' * *
	' * Author: Christopher J. McClellan *
	' * Published under Creative Commons Attribution-Share Alike *
	' * http://creativecommons.org/licenses/by-sa/3.0/ *
	' * You are free to change, distribute, and pretty much do *
	' * whatever you like with the code, but you must give credit *
	' * to the original author and publish any derivitive of this *
	' * code under the same license. *
	' ***************************************************************
	Private Const MaxBoxWidth As Long = 7200 'maximun boxProgress width
	 
	Public Enum ePBarModeType
	 PBarMode_Percent = 0
	 PBarMode_Executing = 1
	End Enum
	 
	Private mMode As ePBarModeType
	Private mCurrentProgress As Long
	Private mSteps As Long
	 
	Public Property Get PercentComplete() As Double
	'read only
	 PercentComplete = mCurrentProgress / mSteps * 100
	End Property
	 
	Public Property Let Mode(PBarMode As ePBarModeType)
	 mMode = PBarMode
	End Property
	 
	Public Property Get Mode() As ePBarModeType
	 Mode = mMode
	End Property
	 
	Public Property Let CurrentProgress(lng As Long)
	' Updating the CurrentProgress property updates the status of the Progress Bar
	 
	 mCurrentProgress = lng
	 ' boxProgress.Width = a percentage of maximum box width
	 Me.boxProgress.Width = (mCurrentProgress / mSteps) * MaxBoxWidth
	 Me.Repaint
	 DoEvents
	End Property
	 
	Public Property Get CurrentProgress() As Long
	' current step of process
	 CurrentProgress = mCurrentProgress
	End Property
	 
	Property Let steps(lng As Long)
	' total number of steps to process
	 mSteps = lng
	End Property
	 
	Public Sub init(steps As Long, Mode As ePBarModeType, Optional strCaption As String = "Loading...")
	' initializes values for progress bar
	 
	Me.Mode = Mode
	 Me.Caption = strCaption
	 mCurrentProgress = 0
	 mSteps = steps
	 Me.boxProgress.Width = 0
	 Me.Visible = True
	End Sub


//////////////////////////
Modulos
//////////////////////////

Option Compare Database
Option Explicit

Function Looping()

On Error Resume Next

Dim db As DAO.Database
Set db = CurrentDb

On Error GoTo ErrorHandler

Dim strSQL As String
Dim rs As DAO.Recordset

strSQL = "Churn"

Set rs = CurrentDb.OpenRecordset(strSQL)
'This line of code instantiates the recordset object!!!

Dim varRecords As Variant
Dim tmpUpdate As String

Dim tmpRut As String
Dim tmpMes As Integer
Dim lastNZ As Integer
Dim i As Integer
Dim j As Integer
Dim tmpProm As Integer

Dim pbar As Form_Progress_Bar
Set pbar = New Form_Progress_Bar
Dim asd As Integer
asd = 0

With rs
    
    If Not .BOF And Not .EOF Then
    'We don’t know if the recordset has any records.
        .MoveLast
        .MoveFirst
        'It is not necessary to move to the last record and then back
        'to the first one but it is good practice to do so.
        
        pbar.init .RecordCount, PBarMode_Percent, "Hey, I'm working here!"
        While (Not .EOF)
        'With this code, we are using a while loop to loop
        'through the records. If we reach the end of the recordset, .EOF
        'will return true and we will exit the while loop.
       
            asd = asd + 1
            pbar.CurrentProgress = asd
            'Get one row from the recordset
            varRecords = rs.GetRows(1)
            tmpMes = varRecords(16, 0)
            tmpRut = varRecords(0, 0)
            
            lastNZ = -100
            j = 15
            For i = 1 To j
                If varRecords(i, 0) > 0 Then
                    'Los meses tienen su propia codificacion y dependen del numero de columna en la tabla
                    lastNZ = i - 3
                End If
            Next i
            
            tmpUpdate = "UPDATE Churn" & _
                        " SET Churn.[Mes ultima factura] ='" & lastNZ & "' " & _
                        " WHERE Churn.[Rut Cliente] = '" & tmpRut & "';"
            db.Execute tmpUpdate
            
            'Debug.Print lastNZ
            'prints info from fields to the immediate window
        Wend
        
    End If
    
    .Close
    'Make sure you close the recordset!
End With

ExitFun:
    db.Close
    Set rs = Nothing
    Set db = Nothing
    Set pbar = Nothing
    'Set it to nothing
    Exit Function
ErrorHandler:
    Resume ExitFun
End Function

++++++++++++++++++++++++++++++

Option Compare Database

Function Looping_Op()
On Error Resume Next

Dim db As DAO.Database
Set db = CurrentDb

On Error GoTo ErrorHandler

Dim strSQL As String
Dim rs As DAO.Recordset

strSQL = "Churn"

Set rs = CurrentDb.OpenRecordset(strSQL)
'This line of code instantiates the recordset object!!!

Dim varRecords As Variant
Dim tmpUpdate As String

Dim tmpProm As Double
Dim tmpRut As String
Dim tmpChurn As String

Dim tmpFacturaReal As Integer
Dim tmpRemanente As Integer
Dim tmpTipo As Integer

Dim pbar As Form_Progress_Bar
Set pbar = New Form_Progress_Bar
Dim asd As Integer
asd = 0

With rs
    
    If Not .BOF And Not .EOF Then
    'We don’t know if the recordset has any records.
        
        .MoveLast
        .MoveFirst
        'It is not necessary to move to the last record and then back
        'to the first one but it is good practice to do so =D.
                        
        pbar.init .RecordCount, PBarMode_Percent, "Hey, I'm still working!"
        While (Not .EOF)
        'With this code, we are using a while loop to loop
        'through the records. If we reach the end of the recordset, .EOF
        'will return true and we will exit the while loop.
       
            'Get one row from the recordset
            varRecords = rs.GetRows(1)
            
            tmpRut = varRecords(0, 0)
            tmpRemanente = varRecords(16, 0)
            tmpFacturaReal = varRecords(17, 0)
            
            asd = asd + 1
            pbar.CurrentProgress = asd
'            Debug.Print asd & " ¬(°-°)/ 1c3"

            'Run Query Update Tipo
            If (tmpRemanente - tmpFacturaReal) >= -1 And (tmpRemanente - tmpFacturaReal) <= 1 Then
               tmpTipo = 1
               'Only if 1 -> "Churn moroso"
               tmpProm = (varRecords((tmpFacturaReal + 3), 0) + varRecords((tmpFacturaReal + 2), 0) + varRecords((tmpFacturaReal + 1), 0)) / 3
               tmpUpdate = "UPDATE Churn" & _
                            " SET Churn.[Promedio] ='" & tmpProm & "' " & _
                            " WHERE Churn.[Rut Cliente] = '" & tmpRut & "';"
               db.Execute tmpUpdate
            Else
                tmpTipo = 0
            End If
            tmpUpdate = "UPDATE Churn" & _
                        " SET Churn.[Tipo] ='" & tmpTipo & "' " & _
                        " WHERE Churn.[Rut Cliente] = '" & tmpRut & "';"
            db.Execute tmpUpdate

'            'Debug.Print tmpFacturaReal
'            If tmpFacturaReal = -100 Then
'                tmpProm = 0
'            Else
'                tmpProm = (varRecords((tmpFacturaReal + 3), 0) + varRecords((tmpFacturaReal + 2), 0) + varRecords((tmpFacturaReal + 1), 0)) / 3
'            End If
'
'             'Run Query Update Prom
'            If tmpFacturaReal <> -100 Then
'                tmpUpdate = "UPDATE Churn" & _
'                            " SET Churn.[Promedio] ='" & tmpProm & "' " & _
'                            " WHERE Churn.[Rut Cliente] = '" & tmpRut & "';"
'                db.Execute tmpUpdate
'            End If
        Wend
    End If
    
    .Close
    'Make sure you close the recordset!
    
End With

'~(*o*)~
ExitSub:
    db.Close

    Set rs = Nothing
    Set db = Nothing
    Set pbar = Nothing
    'Set it to nothing
    Exit Function
ErrorHandler:
    Resume ExitSub
End Function


///////////////////////////////////////////
///////////////////////////////////////////
GR35
///////////////////////////////////////////
///////////////////////////////////////////

Option Compare Database

Private Sub Add_Team_Click()
    On Error GoTo myHandler
    Call runQueries
    Exit Sub
myHandler:
    MsgBox "D:"
    Resume Next
End Sub

'Build the tables Ventas and Consultas with basic fields
Private Sub build_Click()
    
    On Error GoTo myHandler
    Call buildAux
    Exit Sub
myHandler:
    MsgBox "Las tablas ya han sido creadas"
    Resume Next
    
End Sub

'Pupulate table with data from excelTmp
Private Sub Comando3_Click()
    
    Call populate

End Sub

Private Sub Drop_Click()
    
    'Drop tables Ventas and Consultas
    On Error GoTo myHandler
    Call dropAux
    Exit Sub
myHandler:
    MsgBox "Las tablas ya han sido eliminadas"
    Resume Next
    
End Sub

'Test function
Private Sub updateTable_Click()
 
    Dim dbs As DAO.Database
    Dim strField As String
    Set dbs = CurrentDb
    
    ' Select all records in the table
    ' and add them to another table.
    dbs.Execute " INSERT INTO Ventas([01-12-2016]) " _
                & "SELECT [01-12-2016] FROM excelTmp; "
        
    dbs.Close
     
End Sub


///////////////////////////////
Modulos
///////////////////////////////
Option Compare Database

Public Sub buildAux()

    Dim db As DAO.Database
    Set db = CurrentDb
    
    ' Create a table with two text fields.
    db.Execute "CREATE TABLE Ventas"
    db.Execute "CREATE TABLE Consultas"
    
    Dim fldNew As Object
    Dim tbl As Object
        
    strField1 = "id"
    strField2 = "RUT Cliente"
    strField3 = "Nombre Cliente"
    strField4 = "Manager"
    strField5 = "Nombre Manager"
    'strField6 = "Facturacion"
    strField7 = "Tipo Facturacion"
        
    Set tbl = db.TableDefs("Ventas")
        
    'Append fields
    Set fldNew = tbl.CreateField(strField1, dbLong)
    tbl.Fields.Append fldNew
    Set fldNew = tbl.CreateField(strField2, dbText)
    tbl.Fields.Append fldNew
    Set fldNew = tbl.CreateField(strField3, dbText)
    tbl.Fields.Append fldNew
    Set fldNew = tbl.CreateField(strField4, dbInteger)
    tbl.Fields.Append fldNew
    Set fldNew = tbl.CreateField(strField5, dbText)
    tbl.Fields.Append fldNew
    Set fldNew = tbl.CreateField(strField7, dbText)
    tbl.Fields.Append fldNew
        
    'Append data in the new table Ventas
    db.Execute " INSERT INTO Ventas([id],[RUT Cliente],[Nombre Cliente],[Manager],[Nombre Manager],[Tipo Facturacion]) " & _
                " SELECT [id],[Campo1],[Campo2],[Campo3],[Campo4],[Campo6]  FROM excelTmp; "
                   
    Set tbl = db.TableDefs("Consultas")
        
    Set fldNew = tbl.CreateField(strField1, dbLong)
    tbl.Fields.Append fldNew
    Set fldNew = tbl.CreateField(strField2, dbText)
    tbl.Fields.Append fldNew
    Set fldNew = tbl.CreateField(strField3, dbText)
    tbl.Fields.Append fldNew
    Set fldNew = tbl.CreateField(strField4, dbInteger)
    tbl.Fields.Append fldNew
    Set fldNew = tbl.CreateField(strField5, dbText)
    tbl.Fields.Append fldNew
    Set fldNew = tbl.CreateField(strField7, dbText)
    tbl.Fields.Append fldNew
        
    'Append data in the new table Ventas
    db.Execute " INSERT INTO Consultas([id],[RUT Cliente],[Nombre Cliente],[Manager],[Nombre Manager],[Tipo Facturacion]) " & _
                " SELECT [id],[Campo1],[Campo2],[Campo3],[Campo4],[Campo6] FROM excelTmp; "

    db.Close
End Sub

Public Sub populate()

    Dim db As DAO.Database, rst As Recordset
    Dim tbl As DAO.TableDef
    Dim fld As DAO.Field
    Dim n As Integer
    Dim flag As Integer
    
    Set db = CurrentDb
    Set tblSource = db.TableDefs("excelTmp")
    
    'Progress bar
    Dim pbar As Form_Progress_Bar
    Set pbar = New Form_Progress_Bar
    Dim asd As Integer
    asd = 0
    
    On Error Resume Next
    
    Dim strField As String
    Dim tmpStrField As String
    Dim InsertTest As String
    Dim tmpUpdate As String
   
    Dim tblTest As Object
    Dim fldNew As Object
    
    Set tblVentas = db.TableDefs("Ventas")
    Set tblConsultas = db.TableDefs("Consultas")
           
    flag = 1
    n = 1
    pbar.init (db.TableDefs("excelTmp").Fields.Count), PBarMode_Percent, "Hey, I'm thinking"
    'Read n columns, do nothing
    For Each fld In tblSource.Fields
        asd = asd + 1
        pbar.CurrentProgress = asd
        If n < 8 Then
            'fld.Name = CStr(n)
            n = n + 1
        'Read Date columns and copy the data to the proper Date column in Ventas
        'flag = 1
        ElseIf flag = 1 Then
        
            strField = fld.Name
            Set fldNew = tblVentas.CreateField(strField, dbLong)
            tblVentas.Fields.Append fldNew
            flag = 0
            n = n + 1
            
            'Run Query
            tmpUpdate = "UPDATE Ventas" & _
                        " LEFT JOIN excelTmp" & _
                        " ON Ventas.[id] = excelTmp.[id]" & _
                        " SET Ventas.[" & strField & "] = excelTmp.[" & strField & "]" & _
                        " WHERE Ventas.[id] = excelTmp.[id];"
            db.Execute tmpUpdate
            
        'Read the columns next to Date columns for Ventas Table, copy the data in the proper Date column in Consultas
        'flag = 0
        Else
            'Save the name of fields "CampoX"
            tmpStrField = fld.Name
            Set fldNew = tblConsultas.CreateField(strField, dbLong)
            tblConsultas.Fields.Append fldNew
            flag = 1
            n = n + 1
            
            'Run Query, add data from "CampoX" to "DD/MM/YYYY"
            tmpUpdate = "UPDATE Consultas" & _
                        " LEFT JOIN excelTmp" & _
                        " ON Consultas.[id] = excelTmp.[id]" & _
                        " SET Consultas.[" & strField & "] = excelTmp.[" & tmpStrField & "]" & _
                        " WHERE Consultas.[id] = excelTmp.[id];"
            db.Execute tmpUpdate
        End If
        
    Next fld
    
    Set fld = Nothing
    Set tbl = Nothing
    Set db = Nothing
    Set pbar = Nothing
End Sub


Public Sub dropAux()

    Dim dbs As DAO.Database
    Set dbs = CurrentDb
 
    ' Create a table with two text fields.
    dbs.Execute "DROP TABLE Ventas"
    dbs.Execute "DROP TABLE Consultas"
         
    dbs.Close

End Sub

++++++++++++++++++++++++++++++++++++++

Option Compare Database

Public Function runQueries()
On Error Resume Next

    Dim ws As Workspace
    Dim db As DAO.Database
    Dim strSQL As String
    
    Set ws = DBEngine.Workspaces(0)
    Set db = ws.Databases(0)

On Error GoTo Proc_Err
    'start a transaction to ensure all updates are run or rolled back
    ws.BeginTrans

    '1st statement
    strSQL = "ALTER TABLE Ventas ADD Team Text"
    db.Execute strSQL, dbFailOnError
    
    '2nd statement
    strSQL = "ALTER TABLE Consultas ADD Team Text"
    db.Execute strSQL, dbFailOnError
    
    'commit all changes
    ws.CommitTrans
    
    'Add values from queries
    DoCmd.OpenQuery "Ventas Team", , acReadOnly
    DoCmd.OpenQuery "Consultas Team", , acReadOnly

Proc_Exit:
  Set ws = Nothing
  Set db = Nothing
  Exit Function

Proc_Err:
  ws.Rollback
  MsgBox "Error updating: " & Err.Description
  Resume Proc_Exit
End Function

///////////////////////
///////////////////////
Parque
///////////////////////
///////////////////////

Muchos Join sobre Join

///////////////////////
///////////////////////
Retencion
///////////////////////
///////////////////////

Option Compare Database

Private Sub Delete_Click()
    DoCmd.RunSQL "DELETE * FROM Ultima_Fact"
    DoCmd.RunSQL "DELETE * FROM Churn_Resumen"
End Sub

Private Sub Filter_Click()
    MsgBox ("Esta operación puede tardar unos segundos... acepte para continuar")
    Call Looping
    Call Looping_Op
End Sub

Private Sub Form_Current()
End Sub

///////////////////////
Modulos
///////////////////////

Option Compare Database

Private Sub Delete_Click()
    DoCmd.RunSQL "DELETE * FROM Ultima_Fact"
    DoCmd.RunSQL "DELETE * FROM Churn_Resumen"
End Sub

Private Sub Filter_Click()
    MsgBox ("Esta operación puede tardar unos segundos... acepte para continuar")
    Call Looping
    Call Looping_Op
End Sub

Private Sub Form_Current()
End Sub

+++++++++++++++++++++++++++

Option Compare Database

Public Function decode(x As Integer) As String
    Dim res As String
    Select Case x
        Case 1
            res = "octubre_anterior"
        Case 2
            res = "noviembre_anterior"
        Case 3
            res = "diciembre_anterior"
        Case 4
            res = "enero"
        Case 5
            res = "febrero"
        Case 6
            res = "marzo"
        Case 7
            res = "abril"
        Case 8
            res = "mayo"
        Case 9
            res = "junio"
        Case 10
            res = "julio"
        Case 11
            res = "agosto"
        Case 12
            res = "septiembre"
        Case 13
            res = "octubre"
        Case 14
            res = "noviembre"
        Case 15
            res = "diciembre"
        Case -100
            res = "-"
    End Select
    
    decode = res
    
End Function


Public Function encode(x As String) As Integer
    Dim res As Integer
    Select Case x
        Case "octubre_anterior"
            res = 1
        Case "noviembre_anterior"
            res = 2
        Case "diciembre_anterior"
            res = 3
        Case "enero"
            res = 4
        Case "febrero"
            res = 5
        Case "marzo"
            res = 6
        Case "abril"
            res = 7
        Case "mayo"
            res = 8
        Case "junio"
            res = 9
        Case "julio"
            res = 10
        Case "agosto"
            res = 11
        Case "septiembre"
            res = 12
        Case "octubre"
            res = 13
        Case "noviembre"
            res = 14
        Case "diciembre"
            res = 15
        Case "-"
            res = -100
    End Select
    
    encode = res
    
End Function

+++++++++++++++++++++++

Option Compare Database
Option Explicit

Function Looping()

On Error Resume Next

Dim db As DAO.Database
Set db = CurrentDb

On Error GoTo ErrorHandler

Dim strSQL As String
Dim rs As DAO.Recordset

strSQL = "Ultima_Fact"

Set rs = CurrentDb.OpenRecordset(strSQL)
'This line of code instantiates the recordset object!!!

Dim varRecords As Variant
Dim i As Integer
Dim j As Integer
Dim tmpUpdate As String

Dim tmpMes As Integer
Dim lastNZ As Integer
Dim tmpProm As Double
Dim tmpRut As String
Dim tmpTipo As String

Dim tmpFacturaReal As String

With rs
    
    If Not .BOF And Not .EOF Then
    'We don’t know if the recordset has any records.
        
        .MoveLast
        .MoveFirst
        'It is not necessary to move to the last record and then back
        'to the first one but it is good practice to do so.
                
        While (Not .EOF)
        'With this code, we are using a while loop to loop
        'through the records. If we reach the end of the recordset, .EOF
        'will return true and we will exit the while loop.
       
            'Get one row from the recordset
            varRecords = rs.GetRows(1)
            
            tmpMes = varRecords(1, 0)
            tmpRut = varRecords(0, 0)
            
            'Diciembre del año anterior (los meses van de octubre año anterior[mes 0] a diciembre actual[mes 15])
            '
            If tmpMes = 12 Then
                tmpMes = 0
            End If
            'Run Query Update Mes fecha ultima factura
            tmpUpdate = "UPDATE Ultima_Fact" & _
                        " SET Ultima_Fact.[Mes fecha factura] ='" & decode(tmpMes + 3) & "' " & _
                        " WHERE Ultima_Fact.[Rut] = '" & tmpRut & "';"
            db.Execute tmpUpdate
                        
            'Factura Real
            j = 16
            'Find the last non zero and positive field, Mes Factura Real
            'Sometimes lastNz don't exist, in this case ->Churn Prematuro
            lastNZ = -100
            For i = 2 To j
                If varRecords(i, 0) > 0 Then
                    'Los meses tienen su propia codificacion y dependen del numero de columna en la tabla
                    lastNZ = i - 1
                End If
            Next i
            'Border case
            If lastNZ > 16 Then
                lastNZ = -100
            End If
            
            'Run Query Update Factura real
            tmpUpdate = "UPDATE Ultima_Fact" & _
                        " SET Ultima_Fact.[Mes factura real] ='" & decode(lastNZ) & "' " & _
                        " WHERE Ultima_Fact.[Rut] = '" & tmpRut & "';"
            db.Execute tmpUpdate
            
            'Debug.Print "-"
            'prints info from fields to the immediate window
        Wend
        
    End If
    
    .Close
    'Make sure you close the recordset!
End With

ExitFun:
    db.Close
    Set rs = Nothing
    Set db = Nothing
    'Set it to nothing
    Exit Function
ErrorHandler:
    Resume ExitFun
End Function

+++++++++++++++++++++++++++++

Option Compare Database

Function Looping_Op()
On Error Resume Next

Dim db As DAO.Database
Set db = CurrentDb

On Error GoTo ErrorHandler

Dim strSQL As String
Dim rs As DAO.Recordset

strSQL = "Ultima_Fact"

Set rs = CurrentDb.OpenRecordset(strSQL)
'This line of code instantiates the recordset object!!!

Dim varRecords As Variant
Dim tmpUpdate As String

Dim tmpProm As Double
Dim tmpRut As String
Dim tmpTipo As String
Dim tmpChurn As String

Dim tmpFacturaReal As String
Dim tmpFechaUltimaFactura As String
Dim asd As Integer
asd = 1

With rs
    
    If Not .BOF And Not .EOF Then
    'We don’t know if the recordset has any records,
    'so we use this line of code to check. If there are no records
    'we won’t execute any code in the if..end if statement.
        
        .MoveLast
        .MoveFirst
        'It is not necessary to move to the last record and then back
        'to the first one but it is good practice to do so.
                
        While (Not .EOF)
        'With this code, we are using a while loop to loop
        'through the records. If we reach the end of the recordset, .EOF
        'will return true and we will exit the while loop.
       
            'Get one row from the recordset
            varRecords = rs.GetRows(1)

            tmpRut = varRecords(0, 0)
            tmpFacturaReal = varRecords(18, 0)
            tmpFechaUltimaFactura = varRecords(17, 0)
            'Debug.Print encode(tmpFacturaReal) + 2
            tmpTipo = encode(tmpFechaUltimaFactura) - encode(tmpFacturaReal)
            'Debug.Print tmpTipo
            
            'Special cases
            'Zeros everywhere
            If tmpTipo > 16 Then
                tmpTipo = 100
            'Positives everywhere, incomplete year, blank spaces after the last positive
            ElseIf IsNull(varRecords((encode(tmpFacturaReal) + 2), 0)) Then
                tmpTipo = -100
            'December, last month and "Factura Real" >0
            ElseIf varRecords(16, 0) > 0 & Not IsNull(varRecords(16, 0)) Then
                tmpTipo = -101
            End If
            
            'Run Query Update type
            tmpUpdate = "UPDATE Ultima_Fact" & _
                        " SET Ultima_Fact.[Tipo] ='" & tmpTipo & "' " & _
                        " WHERE Ultima_Fact.[Rut] = '" & tmpRut & "';"
            db.Execute tmpUpdate
            
            'Is not "activo"
            If tmpTipo >= -1 Then
                tmpChurn = decode(encode(tmpFacturaReal) + 1)
            Else
                tmpChurn = ""
            End If
            'Run Query Update "Mes Churn"
            tmpUpdate = "UPDATE Ultima_Fact" & _
                        " SET Ultima_Fact.[Mes Churn] ='" & tmpChurn & "' " & _
                        " WHERE Ultima_Fact.[Rut] = '" & tmpRut & "';"
            db.Execute tmpUpdate

            If tmpTipo = 0 Or tmpTipo = 1 Or tmpTipo = -1 Then
                '"Promedio" is only for "churn voluntario" and uses the 3 last month after tmpChurn
                tmpProm = (varRecords(encode(tmpFacturaReal), 0) + varRecords(encode(tmpFacturaReal), 0) + varRecords(encode(tmpFacturaReal) - 1, 0)) / 3
                'Run Query Update Prom

                tmpUpdate = "UPDATE Ultima_Fact" & _
                            " SET Ultima_Fact.[Promedio] ='" & tmpProm & "' " & _
                            " WHERE Ultima_Fact.[Rut] = '" & tmpRut & "';"
                db.Execute tmpUpdate
            End If
            
        Wend
    End If
    
    .Close
    'Make sure you close the recordset!
    
End With

'~(*-*)~
ExitSub:
    db.Close

    Set rs = Nothing
    Set db = Nothing
    'Set it to nothing
    Exit Function
ErrorHandler:
    Resume ExitSub
End Function

//////////////////////////////
RR
//////////////////////////////

Public Function populateSME()

    Dim db As DAO.Database
    Dim tbl As DAO.TableDef
    Dim fld As DAO.Field
    Dim flag As Integer
    
    Set db = CurrentDb
    Set tblSource = db.TableDefs("SME RM")
    
    On Error Resume Next
    
    Dim strField As String
    Dim prevField As String
    Dim tmpStrField As String
    Dim tmpUpdate As String
    Dim fldNew As Object
    
    Set tblResumen = db.TableDefs("Resumen_SME")
         
    flag = 1
    
    Dim pbar As Form_Progress_Bar
    Set pbar = New Form_Progress_Bar
    Dim asd As Integer
    asd = 0
    pbar.init (tblResumen.Fields.Count), PBarMode_Percent, "Hey, I'm working!"
    
    'Read n columns
    For Each fld In tblSource.Fields
        asd = asd + 1
        pbar.CurrentProgress = asd
        
        If flag < 8 Then
            'fld.Name = CStr(n)
            flag = flag + 1
            prevField = fld.Name
            Debug.Print fld.Name
        Else
            strField = "RR " & fld.Name
            Set fldNew = tblResumen.CreateField(strField, dbLong)
            tblResumen.Fields.Append fldNew
            Debug.Print fld.Name & "-" & prevField
'            'Run Query
            tmpUpdate = "UPDATE Resumen_SME" & _
                        " LEFT JOIN [SME RM]" & _
                        " ON Resumen_SME.[Rut Cliente] = [SME RM].[Rut Cliente] AND Resumen_SME.[Producto] = [SME RM].[Producto]" & _
                        " SET Resumen_SME.[" & strField & "] = [SME RM].[" & fld.Name & "] - [SME RM].[" & prevField & "]" & _
                        " WHERE Resumen_SME.[Rut Cliente] = [SME RM].[Rut Cliente] AND Resumen_SME.[Producto] = [SME RM].[Producto];"
            db.Execute tmpUpdate
        End If
        prevField = fld.Name
    Next fld
    
    Set fld = Nothing
    Set tbl = Nothing
    Set db = Nothing
    Set pbar = Nothing
End Function

Public Function populateCanales()

    Dim db As DAO.Database
    Dim tbl As DAO.TableDef
    Dim fld As DAO.Field
    Dim flag As Integer
    
    Set db = CurrentDb
    Set tblSource = db.TableDefs("Canales")
    
    On Error Resume Next
    
    Dim strField As String
    Dim prevField As String
    Dim tmpStrField As String
    Dim tmpUpdate As String

    Dim fldNew As Object
    
    Set tblResumen = db.TableDefs("Resumen_Canales")
         
    flag = 1
    
    Dim pbar As Form_Progress_Bar
    Set pbar = New Form_Progress_Bar
    Dim asd As Integer
    asd = 0
    pbar.init (tblResumen.Fields.Count), PBarMode_Percent, "Hey, I'm still working!"
    
    'Read n columns
    For Each fld In tblSource.Fields
    
        asd = asd + 1
        pbar.CurrentProgress = asd

        If flag < 8 Then
            'fld.Name = CStr(n)
            flag = flag + 1
            prevField = fld.Name
            Debug.Print fld.Name
        Else
            strField = "RR " & fld.Name
            Set fldNew = tblResumen.CreateField(strField, dbLong)
            tblResumen.Fields.Append fldNew
            Debug.Print fld.Name & "-" & prevField
'            'Run Query
            tmpUpdate = "UPDATE Resumen_Canales" & _
                        " LEFT JOIN [Canales]" & _
                        " ON Resumen_Canales.[Rut Cliente] = [Canales].[Rut Cliente] AND Resumen_Canales.[Producto] = [Canales].[Producto]" & _
                        " SET Resumen_Canales.[" & strField & "] = [Canales].[" & fld.Name & "] - [Canales].[" & prevField & "]" & _
                        " WHERE Resumen_Canales.[Rut Cliente] = [Canales].[Rut Cliente] AND Resumen_Canales.[Producto] = [Canales].[Producto];"
            db.Execute tmpUpdate
        End If
        prevField = fld.Name
    Next fld
    
    Set fld = Nothing
    Set tbl = Nothing
    Set db = Nothing
    Set pbar = Nothing
End Function


