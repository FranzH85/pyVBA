Attribute VB_Name = "ExcelDevelop"
Option Explicit

Sub TestTime()
    Dim ExcelTable As New cPyExcelTable
    Dim SqlTable As New cPySqlTable
    Dim StartZeit As Double
    Dim EndZeit As Double
    Dim MyRange As Range
    
    StartZeit = Timer
    ExcelTable.TableRangeToEnd ThisWorkbook.Sheets("TestTime").Range("A1")
    Set SqlTable.SqlTable = ExcelTable.ExcelTable
    SqlTable.CreateTable "TestTimeTable", True, GetFolderPath & "\Sternenflotte.accdb"
    SqlTable.Insert "TestTimeTable", GetFolderPath & "\Sternenflotte.accdb"
    EndZeit = Timer
    Debug.Print "Dauer: " & Format(EndZeit - StartZeit, "0.000") & " Sekunden"
End Sub

Sub ImportTableFromAccess()
    Dim ExcelTable As New cPyExcelTable
    Dim SqlTable As New cPySqlTable
    Dim StartZeit As Double
    Dim EndZeit As Double
    Dim MyRange As Range
    
    SqlTable.Append "ArtikelNr"
    SqlTable.Append "Bezeichnung"
    SqlTable.Append "Preis"
    
    StartZeit = Timer
    SqlTable.GetSelect "Artikel", , , , GetFolderPath & "\Sternenflotte.accdb"
    Set ExcelTable.ExcelTable = SqlTable.SqlTable
    ExcelTable.TableToRange ThisWorkbook.Sheets("Artikel").Range("A1")
    EndZeit = Timer
    Debug.Print "Dauer: " & Format(EndZeit - StartZeit, "0.000") & " Sekunden"

End Sub

Sub LoadArtikelBestandUebersicht()
    Dim ExcelTable As New cPyExcelTable
    Dim SqlTable As New cPySqlTable
    
    SqlTable.GetSelectNoNameInit "ArtikelBestandUebersicht", , , , GetFolderPath & "\Sternenflotte.accdb"
    
    Set ExcelTable.ExcelTable = SqlTable.SqlTable
    ExcelTable.TableToRange ThisWorkbook.Sheets("ArtikelBestandUebersicht").Range("A1")
    
End Sub

Public Function GetFolderPath() As String
    Dim currentWorkbook As Workbook
    Set currentWorkbook = ThisWorkbook
    
    GetFolderPath = currentWorkbook.Path
End Function



