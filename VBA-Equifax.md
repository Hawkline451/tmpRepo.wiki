Option Compare Database

Private Sub build_Click()
 
    Dim db As DAO.Database
    Set db = CurrentDb

    ' Create a table with two text fields.
    db.Execute "CREATE TABLE Ventas"
    db.Execute "CREATE TABLE Consultas"
        
    Dim fldNew As Object
    Dim tbl As Object
    
    strField1 = "1"
    strField2 = "RUT Cliente"
    strField3 = "Nombre Cliente"
    strField4 = "Manager"
    strField5 = "Nombre Manager"
    'strField6 = "Facturacion"
    strField7 = "Tipo Facturacion"
    
    Set tbl = db.TableDefs("Ventas")
    
    Set fldNew = tbl.CreateField(strField1, dbLong)
    tbl.Fields.Append fldNew
    Set fldNew = tbl.CreateField(strField2, dbText)
    tbl.Fields.Append fldNew
    Set fldNew = tbl.CreateField(strField3, dbText)
    tbl.Fields.Append fldNew
    Set fldNew = tbl.CreateField(strField4, dbText)
    tbl.Fields.Append fldNew
    Set fldNew = tbl.CreateField(strField5, dbText)
    tbl.Fields.Append fldNew
    Set fldNew = tbl.CreateField(strField7, dbText)
    tbl.Fields.Append fldNew
    
    db.Execute " INSERT INTO Ventas([1],[RUT Cliente],[Nombre Cliente],[Manager],[Nombre Manager],[Tipo Facturacion]) " & _
               " SELECT [1],[2],[3],[4],[5],[7]  FROM t1; "
               
    Set tbl = db.TableDefs("Consultas")
    
    Set fldNew = tbl.CreateField(strField1, dbLong)
    tbl.Fields.Append fldNew
    Set fldNew = tbl.CreateField(strField2, dbText)
    tbl.Fields.Append fldNew
    Set fldNew = tbl.CreateField(strField3, dbText)
    tbl.Fields.Append fldNew
    Set fldNew = tbl.CreateField(strField4, dbText)
    tbl.Fields.Append fldNew
    Set fldNew = tbl.CreateField(strField5, dbText)
    tbl.Fields.Append fldNew
    Set fldNew = tbl.CreateField(strField7, dbText)
    tbl.Fields.Append fldNew
    
    db.Execute " INSERT INTO Consultas([1],[RUT Cliente],[Nombre Cliente],[Manager],[Nombre Manager],[Tipo Facturacion]) " & _
               " SELECT [1],[2],[3],[4],[5],[7] FROM t1; "
        
 
    db.Close

End Sub

Private Sub Comando0_Click()
    
    Dim db As DAO.Database
    Dim tbl As DAO.TableDef
    Dim fld As DAO.Field
    Dim n As Integer
    
    Set db = CurrentDb
    Set tbl = db.TableDefs("t1")
    
    On Error Resume Next
    
    n = 1
    For Each fld In tbl.Fields
        If n < 8 Then
            fld.Name = CStr(n)
            n = n + 1
        Else
            fld.Name = "a" + CStr(n)
            n = n + 1
        End If
        
    Next fld

    
    Set fld = Nothing
    Set tbl = Nothing
    Set db = Nothing


End Sub

Private Sub Comando16_Click()

End Sub

Private Sub Comando3_Click()
    
    Dim db As DAO.Database, rst As Recordset
    Dim tbl As DAO.TableDef
    Dim fld As DAO.Field
    Dim n As Integer
    Dim flag As Integer
    
    Set db = CurrentDb
    Set tblSource = db.TableDefs("t1")
    
    On Error Resume Next
    
    Dim strField As String
    Dim tmpStrField As String
   
    Dim tblTest As Object
    Dim fldNew As Object
    
    Dim tmpUpdate As String

    Set tblVentas = db.TableDefs("Ventas")
    Set tblConsultas = db.TableDefs("Consultas")
           
    flag = 1
    n = 1
    For Each fld In tblSource.Fields
        If n < 8 Then
            'fld.Name = CStr(n)
            n = n + 1
            
        ElseIf flag = 1 Then
        
            strField = fld.Name
            Set fldNew = tblVentas.CreateField(strField, dbLong)
            tblVentas.Fields.Append fldNew
            flag = 0
            n = n + 1
            
            tmpUpdate = "UPDATE Ventas" & _
                        " LEFT JOIN t1" & _
                        " ON Ventas.[1] = t1.[1]" & _
                        " SET Ventas.[" & strField & "] = t1.[" & strField & "]" & _
                        " WHERE Ventas.[1] = t1.[1];"

            db.Execute tmpUpdate
            
        'flag = 0
        Else
            
            tmpStrField = fld.Name
            Set fldNew = tblConsultas.CreateField(strField, dbLong)
            tblConsultas.Fields.Append fldNew
            flag = 1
            n = n + 1
            
            tmpUpdate = "UPDATE Consultas" & _
                        " LEFT JOIN t1" & _
                        " ON Consultas.[1] = t1.[1]" & _
                        " SET Consultas.[" & strField & "] = t1.[" & tmpStrField & "]" & _
                        " WHERE Consultas.[1] = t1.[1];"
                        
            db.Execute tmpUpdate
        End If
        
    Next fld

    
    Set fld = Nothing
    Set tbl = Nothing
    Set db = Nothing

End Sub

Private Sub Drop_Click()

    Dim dbs As DAO.Database
    Set dbs = CurrentDb
 
    ' Create a table with two text fields.
    dbs.Execute "DROP TABLE Ventas"
    dbs.Execute "DROP TABLE Consultas"
         
    dbs.Close

End Sub

Private Sub updateTable_Click()
 
    Dim dbs As DAO.Database
    Dim strField As String
    Set dbs = CurrentDb
    
    ' Select all records in the table
    ' and add them to another table.
    dbs.Execute " INSERT INTO Ventas([01-12-2016]) " _
                & "SELECT [01-12-2016] FROM t1; "
        
    dbs.Close
     
End Sub