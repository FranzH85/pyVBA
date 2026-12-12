VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cPySqlTable"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' ==============================================================================
' CLASS: cPySqlTable
' DEVELOPER: Franz Hardinger
' HOMEPAGE / YOUTUBE: "Python dic list stile in vba"
' GITHUB: https://github.com
'
' REQUIREMENTS (WINDOWS ONLY):
' Uses Late Binding for DAO.DBEngine.120 (ACE / Jet Database Engine).
' No manual VBA References (Tools -> References) required!
' Requires 'cPyDicList.cls' from the pyVBA Core Framework.
' ==============================================================================
' LICENSE: MIT License
'
' Copyright (c) 2026 Franz Hardinger
'
' Permission is hereby granted, free of charge, to any person obtaining a copy
' of this software and associated documentation files (the "Software"), to deal
' in the Software without restriction, including without limitation the rights
' to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
' copies of the Software, and to permit persons to whom the Software is
' furnished to do so, subject to the following conditions:
'
' The above copyright notice and this permission notice shall be included in all
' copies or substantial portions of the Software.
'
' THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
' IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
' FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
' AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
' LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
' OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
' SOFTWARE.
' ==============================================================================
'
' DESCRIPTION:
' A high-speed, zero-reference SQL and MS Access table wrapper for Windows VBA
' built natively on top of 'cPyDicList'. Provides Python-like bracket-indexing
' (Table("Column", Row)), fast GetRows reading, transaction-safe batch Insert,
' Update, Delete, and dynamic Access table management across Access, Excel,
' and Word.
' ==============================================================================

Const dbOpenDynaset As Long = 2
Const dbSeeChanges As Long = 512
Const dbAppendOnly As Long = 8
Const dbFailOnError As Long = 128

Public SqlTable As cPyDicList

Private Sub Class_Initialize()
    Set SqlTable = New cPyDicList
End Sub

Property Get Value(ColumnName_ As String, Optional RowIndex_ As Long = 0) As Variant
Attribute Value.VB_UserMemId = 0
    Value = SqlTable(ColumnName_).ValueIndex(RowIndex_)
End Property
 
Property Let Value(ColumnName_ As String, Optional RowIndex_ As Long = 0, Value_ As Variant)
Attribute Value.VB_UserMemId = 0
    SqlTable(ColumnName_).ValueIndex(RowIndex_) = Value_
End Property

Sub Append(ColumnName As String, Optional Value As Variant = Null, Optional ColumnType As Long = 0)
    Dim I As Long
        
    SqlTable.Append ColumnName, New cPyDicList
    SqlTable.LastValue.MyTyp = ColumnType
    
    If Not IsNull(Value) Then
        SqlTable.LastValue.SetNewMaxIndex 0
        SqlTable.LastValue.UpdateWithIndex 0, "", Value
    End If
    
    If SqlTable.Imax > 0 Then
        SqlTable.LastValue.SetNewMaxIndex SqlTable.ValueIndex(0).Imax
        If Not IsNull(Value) Then
            For I = 1 To SqlTable.ValueIndex(0).Imax
                SqlTable.LastValue.UpdateWithIndex I, "", Value
            Next I
        End If
    End If
End Sub

Property Get ImaxColumn() As Long
    ImaxColumn = SqlTable.Imax
End Property

Property Get ImaxRow() As Long
    ImaxRow = SqlTable.ValueIndex(0).Imax
End Property

Sub SetNewMaxIndex(NewMaxIndex_ As Long)
    Dim I As Long
    
    For I = 0 To SqlTable.Imax
        SqlTable.ValueIndex(I).SetNewMaxIndex NewMaxIndex_
    Next I
End Sub

Sub GetSelect(TableName_ As String, Optional WHERE_ As String, Optional DISTINCT_ As Boolean, Optional OrderBy_ As String, Optional DbPath_ As String = "")
    Dim dbe As Object
    Dim db As Object
    Dim rs As Object
    Dim I As Long
    Dim SqlString As String

    SqlString = SqlTable.Key(0)

    For I = 1 To SqlTable.Imax
        SqlString = SqlString & ", " & SqlTable.Key(I)
    Next I

    If DISTINCT_ Then
        SqlString = "SELECT DISTINCT " & SqlString
    Else
        SqlString = "SELECT " & SqlString
    End If
    
    SqlString = SqlString & " FROM " & TableName_
    
    If WHERE_ <> "" Then
        SqlString = SqlString & " WHERE " & WHERE_ & " "
    End If

    If OrderBy_ <> "" Then
        SqlString = SqlString & " ORDER BY " & OrderBy_ & " "
    End If

    SqlString = SqlString & ";"

    Set dbe = GetDbEngine(DbPath_)
    If DbPath_ = "" Then Set db = dbe(0)(0) Else Set db = dbe.OpenDatabase(DbPath_)

    Set rs = db.OpenRecordset(SqlString, dbOpenDynaset, dbSeeChanges)
    ReadRows rs
    rs.Close
    If DbPath_ <> "" Then db.Close
    
End Sub

Sub GetSelectNoNameInit(TableName_ As String, Optional WHERE_ As String, Optional DISTINCT_ As Boolean, Optional OrderBy_ As String, Optional DbPath_ As String = "")
    Dim dbe As Object
    Dim db As Object
    Dim rs As Object
    Dim SqlString As String

    If DISTINCT_ Then
        SqlString = "SELECT DISTINCT * " & SqlString
    Else
        SqlString = "SELECT * " & SqlString
    End If
    
    SqlString = SqlString & " FROM " & TableName_
    
    If WHERE_ <> "" Then
        SqlString = SqlString & " WHERE " & WHERE_ & " "
    End If

    If OrderBy_ <> "" Then
        SqlString = SqlString & " ORDER BY " & OrderBy_ & " "
    End If

    SqlString = SqlString & ";"

    Set dbe = GetDbEngine(DbPath_)
    If DbPath_ = "" Then Set db = dbe(0)(0) Else Set db = dbe.OpenDatabase(DbPath_)

    Set rs = db.OpenRecordset(SqlString, dbOpenDynaset, dbSeeChanges)
    ReadRowsNoNameInit rs
    rs.Close
    If DbPath_ <> "" Then db.Close
    
End Sub

Private Function GetSelectToX(rs_ As Object, TableName_ As String, Optional WHERE_ As String, Optional DISTINCT_ As Boolean, Optional OrderBy_ As String, Optional DbPath_ As String = "") As Object
    Dim dbe As Object
    Dim db As Object
    Dim I As Long
    Dim SqlString As String

    If SqlTable.Imax > -1 Then
        SqlString = SqlTable.Key(0)
    
        For I = 1 To SqlTable.Imax
            SqlString = SqlString & ", " & SqlTable.Key(I)
        Next I
    Else
        SqlString = "*"
    End If

    If DISTINCT_ Then
        SqlString = "SELECT DISTINCT " & SqlString
    Else
        SqlString = "SELECT " & SqlString
    End If
    
    SqlString = SqlString & " FROM " & TableName_
    
    If WHERE_ <> "" Then
        SqlString = SqlString & " WHERE " & WHERE_ & " "
    End If

    If OrderBy_ <> "" Then
        SqlString = SqlString & " ORDER BY " & OrderBy_ & " "
    End If

    SqlString = SqlString & ";"

    Set dbe = GetDbEngine(DbPath_)
    If DbPath_ = "" Then Set db = dbe(0)(0) Else Set db = dbe.OpenDatabase(DbPath_)

    Set rs_ = db.OpenRecordset(SqlString, dbOpenDynaset, dbSeeChanges)
    Set GetSelectToX = db
End Function

Sub GetSelectToXmlAttributesStruct(TagsName_ As String, TableName_ As String, Optional WHERE_ As String, Optional DISTINCT_ As Boolean, Optional OrderBy_ As String, Optional DbPath_ As String = "")
    Dim db As Object
    Dim rs As Object

    Set db = GetSelectToX(rs, TableName_, WHERE_, DISTINCT_, OrderBy_, DbPath_)
    ReadRowsToXmlAttributesStruct rs, TagsName_
    rs.Close
    If DbPath_ <> "" Then db.Close
    
End Sub

Sub GetSelectToJsonStruct(TableName_ As String, Optional WHERE_ As String, Optional DISTINCT_ As Boolean, Optional OrderBy_ As String, Optional DbPath_ As String = "")
    Dim db As Object
    Dim rs As Object

    Set db = GetSelectToX(rs, TableName_, WHERE_, DISTINCT_, OrderBy_, DbPath_)
    ReadRowsToJsonStruct rs
    rs.Close
    If DbPath_ <> "" Then db.Close
    
End Sub

Private Function GetDbEngine(Optional DbPath_ As String = "") As Object
    Dim MyApplication As Object
    
    If Application.Name = "Microsoft Access" And DbPath_ = "" Then
        Set MyApplication = Application
        Set GetDbEngine = MyApplication.DBEngine
    Else
        Set GetDbEngine = CreateObject("DAO.DBEngine.120")
    End If
End Function

Sub ReadRows(ByRef rs As Variant)
    Dim I As Long
    Dim I2max As Long
    Dim I2 As Long
    Dim Data As Variant

    If rs.EOF Then
        SetNewMaxIndex -1
        Exit Sub
    End If

    rs.MoveLast
    I2max = rs.RecordCount
    rs.MoveFirst
    Data = rs.GetRows(I2max)
    
    I2max = I2max - 1
    
    SetNewMaxIndex I2max
    
    For I = 0 To SqlTable.Imax
        For I2 = 0 To I2max
            SqlTable.ValueIndex(I).UpdateWithIndex I2, "", Data(I, I2)
        Next I2
    Next I
    
End Sub

Sub ReadRowsNoNameInit(ByRef rs As Variant, Optional withID As Boolean = False)
    Dim I As Long
    Dim Imax As Long
    Dim I2 As Long
    Dim I2max As Long
    Dim Data As Variant
    Dim CurrentColumn As cPyDicList
    

    Imax = rs.Fields.Count - 1
    
    If rs.EOF Then
        SetNewMaxIndex -1
    Else
        rs.MoveLast
        I2max = rs.RecordCount
        rs.MoveFirst
        Data = rs.GetRows(I2max)
    End If
    
    I2max = I2max - 1

    For I = 0 To Imax
        If rs.Fields(I).Name <> "ID" Or withID Then
            If Not SqlTable.Exists(rs.Fields(I).Name) Then
                Select Case rs.Fields(I).Type
                    Case 10
                        Append rs.Fields(I).Name
                    Case 4
                        Append rs.Fields(I).Name, , 1
                    Case 101
                        Append rs.Fields(I).Name, , 1
                    Case Else
                        Append rs.Fields(I).Name, , 1
                End Select
            End If
        End If
    Next I
    
    SetNewMaxIndex I2max
    
    For I = 0 To Imax
        If rs.Fields(I).Name <> "ID" Or withID Then
            Set CurrentColumn = SqlTable(rs.Fields(I).Name)
            For I2 = 0 To I2max
                CurrentColumn.UpdateWithIndex I2, "", Data(I, I2)
            Next I2
        End If
    Next I
    
End Sub

Sub ReadRowsToXmlAttributesStruct(ByRef rs As Variant, TagsName_ As String)
    Dim I As Long
    Dim Imax As Long
    Dim I2 As Long
    Dim Data As Variant
    Dim MyColumnName() As String
    Dim maxColumn As Long
    Dim currentData As Variant

    If rs.EOF Then
        SetNewMaxIndex -1
        Exit Sub
    End If

    rs.MoveLast
    Imax = rs.RecordCount
    rs.MoveFirst
    Data = rs.GetRows(Imax)
    
    maxColumn = rs.Fields.Count - 1
    ReDim MyColumnName(maxColumn)
    
    For I = 0 To maxColumn
        MyColumnName(I) = rs.Fields(I).Name
    Next I

    Set SqlTable = New cPyDicList
    
    Imax = Imax - 1
    SqlTable.SetNewMaxIndex Imax
    
    For I = 0 To Imax
        SqlTable.UpdateWithIndex I, TagsName_, New cPyDicList
        Set SqlTable.ValueIndex(I).MyTyp = New cPyDicList
        
        SqlTable.ValueIndex(I).MyTyp.SetNewMaxIndex maxColumn
        
        For I2 = 0 To maxColumn
            currentData = Data(I2, I)
            SqlTable.ValueIndex(I).MyTyp.UpdateWithIndex I2, MyColumnName(I2), currentData
        Next I2
    Next I
    
End Sub

Sub ReadRowsToJsonStruct(ByRef rs As Variant)
    Dim I As Long
    Dim Imax As Long
    Dim I2 As Long
    Dim Data As Variant
    Dim maxColumn As Long
    Dim currentData As Variant
    
    maxColumn = rs.Fields.Count - 1
    
    If maxColumn < 0 Then
        SetNewMaxIndex -1
        Exit Sub
    End If
    
    Set SqlTable = New cPyDicList
    SqlTable.MyTyp = "Object"
    
    SqlTable.SetNewMaxIndex 1
    
    SqlTable.UpdateWithIndex 0, "columns", New cPyDicList
    SqlTable.ValueIndex(0).MyTyp = "Array"
    
    SqlTable.ValueIndex(0).SetNewMaxIndex maxColumn
    
    For I = 0 To maxColumn
        SqlTable.ValueIndex(0).UpdateWithIndex I, rs.Fields(I).Name, New cPyDicList
        SqlTable.ValueIndex(0).ValueIndex(I).MyTyp = "Object"
        
        SqlTable.ValueIndex(0).ValueIndex(I).SetNewMaxIndex 4
        
        SqlTable.ValueIndex(0).ValueIndex(I).UpdateWithIndex 0, "field", rs.Fields(I).Name
        SqlTable.ValueIndex(0).ValueIndex(I).UpdateWithIndex 1, "headerName", rs.Fields(I).Name
        
        Select Case rs.Fields(I).Type
            Case 1, 11
                SqlTable.ValueIndex(0).ValueIndex(I).UpdateWithIndex 2, "type", "boolean"
            Case 2, 3, 4, 5, 6, 7, 14, 16, 17, 18, 19, 20, 21, 131, 139
                SqlTable.ValueIndex(0).ValueIndex(I).UpdateWithIndex 2, "type", "number"
            Case 8, 22, 23, 64, 133, 134, 135
                SqlTable.ValueIndex(0).ValueIndex(I).UpdateWithIndex 2, "type", "date"
            Case 10, 12, 15, 72, 129, 130, 200, 201, 202, 203
                SqlTable.ValueIndex(0).ValueIndex(I).UpdateWithIndex 2, "type", "text"
            Case 9, 101, 128, 204, 205
                SqlTable.ValueIndex(0).ValueIndex(I).UpdateWithIndex 2, "type", "binary"
            Case Else
                SqlTable.ValueIndex(0).ValueIndex(I).UpdateWithIndex 2, "type", "text"
        End Select
        
        SqlTable.ValueIndex(0).ValueIndex(I).UpdateWithIndex 3, "editable", True
        SqlTable.ValueIndex(0).ValueIndex(I).UpdateWithIndex 4, "width", 150
        
    Next I
    
    SqlTable.UpdateWithIndex 1, "rows", New cPyDicList
    SqlTable.ValueIndex(1).MyTyp = "Array"
    
    If rs.EOF Then
        Exit Sub
    End If

    rs.MoveLast
    Imax = rs.RecordCount
    rs.MoveFirst
    Data = rs.GetRows(Imax)

    Imax = Imax - 1
    
    SqlTable.ValueIndex(1).SetNewMaxIndex Imax

    For I = 0 To Imax
        SqlTable.ValueIndex(1).UpdateWithIndex I, "", New cPyDicList
        SqlTable.ValueIndex(1).ValueIndex(I).MyTyp = "Object"
        
        SqlTable.ValueIndex(1).ValueIndex(I).SetNewMaxIndex maxColumn

        For I2 = 0 To maxColumn
            currentData = Data(I2, I)
            SqlTable.ValueIndex(1).ValueIndex(I).UpdateWithIndex I2, rs.Fields(I2).Name, currentData
        Next I2
    Next I
    
End Sub

Sub Insert(TableName_ As String, Optional DbPath_ As String = "")
    Dim dbe As Object
    Dim db As Object
    Dim rs As Object
    Dim NameRevI() As Long
    Dim I As Long
    Dim I2 As Long
    Dim I2max As Long
    Dim InTrans As Boolean

    If SqlTable.Imax < 0 Or ImaxRow < 0 Then Exit Sub

    On Error GoTo ErrHandler
    Set dbe = GetDbEngine(DbPath_)
    If DbPath_ = "" Then Set db = dbe(0)(0) Else Set db = dbe.OpenDatabase(DbPath_)

    dbe.BeginTrans
    InTrans = True

    Set rs = db.OpenRecordset(TableName_, dbOpenDynaset, dbAppendOnly Or dbSeeChanges)
    
    ReDim NameRevI(SqlTable.Imax)
    I2max = rs.Fields.Count - 1
    
    For I = 0 To SqlTable.Imax
        NameRevI(I) = -1
        For I2 = 0 To I2max
            If StrComp(SqlTable.Key(I), rs.Fields(I2).Name, vbTextCompare) = 0 Then
                NameRevI(I) = I2
                Exit For
            End If
        Next I2
    Next I
    
    For I = 0 To ImaxRow
        rs.AddNew
        For I2 = 0 To SqlTable.Imax
            If NameRevI(I2) >= 0 Then
                rs.Fields(NameRevI(I2)).Value = SqlTable.ValueIndex(I2).ValueIndex(I)
            End If
        Next I2
        rs.Update
    Next I
    
    rs.Close
    dbe.CommitTrans
    InTrans = False

    If DbPath_ <> "" Then db.Close
    Exit Sub

ErrHandler:
    If Not rs Is Nothing Then rs.Close
    If InTrans Then dbe.Rollback
    If DbPath_ <> "" And Not db Is Nothing Then db.Close
    Err.Raise Err.Number, Err.Source, Err.Description
End Sub

Sub Update(TableName_ As String, Optional WHERE_ As String, Optional DbPath_ As String = "")
    Dim dbe As Object
    Dim db As Object
    Dim I As Long
    Dim SetString As String
    Dim WhereString As String
    Dim SqlString As String

    If SqlTable.ValueIndex(0).MyTyp = 1 Then
        If IsNull(SqlTable.ValueIndex(0).ValueIndex(0)) Or IsEmpty(SqlTable.ValueIndex(0).ValueIndex(0)) Then
            SetString = SqlTable.Key(0) & " = 0"
        Else
            SetString = SqlTable.Key(0) & " = " & Replace(SqlTable.ValueIndex(0).ValueIndex(0), ",", ".")
        End If
    Else
        SetString = SqlTable.Key(0) & " = '" & Replace(SqlTable.ValueIndex(0).ValueIndex(0) & "", "'", "''") & "'"
    End If

    For I = 1 To SqlTable.Imax
        If SqlTable.ValueIndex(I).MyTyp = 1 Then
            If IsNull(SqlTable.ValueIndex(I).ValueIndex(0)) Or IsEmpty(SqlTable.ValueIndex(I).ValueIndex(0)) Then
                SetString = SetString & ", " & SqlTable.Key(I) & " = 0"
            Else
                SetString = SetString & ", " & SqlTable.Key(I) & " = " & Replace(SqlTable.ValueIndex(I).ValueIndex(0), ",", ".")
            End If
        Else
            SetString = SetString & ", " & SqlTable.Key(I) & " = '" & Replace(SqlTable.ValueIndex(I).ValueIndex(0) & "", "'", "''") & "'"
        End If
    Next I

    If WHERE_ <> "" Then
        WhereString = " WHERE " & WHERE_
    End If

    SqlString = "UPDATE " & TableName_ & " SET " & SetString & WhereString & ";"

    Set dbe = GetDbEngine(DbPath_)
    If DbPath_ = "" Then Set db = dbe(0)(0) Else Set db = dbe.OpenDatabase(DbPath_)

    db.Execute SqlString, dbFailOnError
    If DbPath_ <> "" Then db.Close
End Sub

Property Get ColumnName(ColumnIndex_ As Long) As String
    ColumnName = SqlTable.Key(ColumnIndex_)
End Property
 
Property Let ColumnName(ColumnIndex_ As Long, Name_ As String)
    SqlTable.Key(ColumnIndex_) = Name_
End Property

Sub DeleteColumn(ColumnName_ As String)
    Dim I As Long
    
    If SqlTable.Exists(ColumnName_) Then
        For I = SqlTable.GetKeyIndex(ColumnName_) To SqlTable.Imax - 1
            SqlTable.UpdateWithIndex I, SqlTable.Key(I + 1), SqlTable.ValueIndex(I + 1)
        Next I
        
        SqlTable.SetNewMaxIndex SqlTable.Imax - 1
        
    Else
        Err.Raise Number:=vbObjectError + 516, _
              Source:="cPySqlTable.DeleteColumn", _
              Description:="Spalte " & ColumnName_ & " nicht vorhanden!"
    End If
End Sub

Sub CreateTable(TableName_ As String, Optional withID_ As Boolean = False, Optional DbPath_ As String = "")
    Dim dbe As Object
    Dim db As Object
    Dim I As Long
    Dim ColDef As String
    Dim SqlString As String


    If IsNotAccessDb("CreateTable", DbPath_) Then Exit Sub

    If SqlTable.Imax < 0 Then Exit Sub

    If withID_ Then
        ColDef = "ID COUNTER PRIMARY KEY"
    End If

    For I = 0 To SqlTable.Imax
        If ColDef <> "" Then ColDef = ColDef & ", "
        If SqlTable.ValueIndex(I).MyTyp = 1 Then
            ColDef = ColDef & "[" & SqlTable.Key(I) & "] DOUBLE"
        Else
            ColDef = ColDef & "[" & SqlTable.Key(I) & "] TEXT(255)"
        End If
    Next I

    SqlString = "CREATE TABLE " & TableName_ & " (" & ColDef & ");"

    Set dbe = GetDbEngine(DbPath_)
    If DbPath_ = "" Then Set db = dbe(0)(0) Else Set db = dbe.OpenDatabase(DbPath_)

    db.Execute SqlString, dbFailOnError
    db.TableDefs.Refresh
    If DbPath_ <> "" Then db.Close
End Sub

Sub DeleteTable(TableName_ As String, Optional DbPath_ As String = "")
    Dim dbe As Object
    Dim db As Object
    Dim td As Object

    If IsNotAccessDb("DeleteTable", DbPath_) Then Exit Sub

    Set dbe = GetDbEngine(DbPath_)
    If DbPath_ = "" Then Set db = dbe(0)(0) Else Set db = dbe.OpenDatabase(DbPath_)

    For Each td In db.TableDefs
        If StrComp(td.Name, TableName_, vbTextCompare) = 0 Then
            db.TableDefs.Delete td.Name
            db.TableDefs.Refresh
            Exit For
        End If
    Next td

    If DbPath_ <> "" Then db.Close
End Sub

Sub Delete(TableName_ As String, Optional WHERE_ As String = "", Optional DbPath_ As String = "")
    Dim dbe As Object
    Dim db As Object
    Dim SqlString As String

    SqlString = "DELETE FROM " & TableName_

    If WHERE_ <> "" Then
        SqlString = SqlString & " WHERE " & WHERE_
    End If

    SqlString = SqlString & ";"

    Set dbe = GetDbEngine(DbPath_)
    If DbPath_ = "" Then Set db = dbe(0)(0) Else Set db = dbe.OpenDatabase(DbPath_)

    db.Execute SqlString, dbFailOnError
    If DbPath_ <> "" Then db.Close
End Sub

Sub RunQuery(QueryName_ As String, Optional Params_ As cPyDicList = Nothing, Optional DbPath_ As String = "")
    Dim dbe As Object
    Dim db As Object
    Dim qd As Object
    Dim I As Long
    
    If IsNotAccessDb("RunQuery", DbPath_) Then Exit Sub

    Set dbe = GetDbEngine(DbPath_)
    If DbPath_ = "" Then Set db = dbe(0)(0) Else Set db = dbe.OpenDatabase(DbPath_)

    Set qd = db.QueryDefs(QueryName_)

    If Not Params_ Is Nothing Then
        For I = 0 To Params_.Imax
            qd.Parameters(Params_.Key(I)).Value = Params_.ValueIndex(I)
        Next I
    End If

    qd.Execute dbFailOnError
    If DbPath_ <> "" Then db.Close
End Sub

Private Function IsNotAccessDb(MethodName_ As String, Optional DbPath_ As String = "") As Boolean
    Dim DotPos As Long
    Dim Ext As String
    Dim IsAccess As Boolean

    If DbPath_ = "" And Application.Name = "Microsoft Access" Then Exit Function

    DotPos = InStrRev(DbPath_, ".")
    If DotPos > 0 Then
        Ext = LCase$(Mid$(DbPath_, DotPos))
        IsAccess = (Ext = ".accdb" Or Ext = ".mdb")
    End If

    If Not IsAccess Then
        IsNotAccessDb = True
        Err.Raise vbObjectError + 1001, "cPySqlTable." & MethodName_, MethodName_ & " is only supported for Microsoft Access databases (.accdb / .mdb)."
    End If
End Function



