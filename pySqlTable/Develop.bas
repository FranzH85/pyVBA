Attribute VB_Name = "Develop"
Option Explicit

Sub VBA_Export()
    Dim VBA_ImportExport As New cVBA_ImportExport
    
    VBA_ImportExport.Export
End Sub

Sub VBA_Import()
    Dim VBA_ImportExport As New cVBA_ImportExport
    
    VBA_ImportExport.Import
End Sub

Sub Demo_Readme_Tabelle_Erstellen()
    Dim Tbl As New cPySqlTable
    Dim DbPath As String
    Dim StartZeit As Double
    Dim EndZeit As Double


    ' 1. Falls bereits vorhanden, sauber löschen
    Tbl.DeleteTable "Artikel"

    ' 2. Exakt die Spalten aus der README anlegen (0 = Text, 1 = Zahl)
    Tbl.Append "ArtikelNr", , 0
    Tbl.Append "Bezeichnung", , 0
    Tbl.Append "Preis", , 1

    ' 3. Access-Tabelle mit AutoWert-ID erstellen
    Tbl.CreateTable "Artikel", True

    ' 4. Platz für 5 Datensätze (Index 0 bis 4) im RAM reservieren
    Tbl.SetNewMaxIndex 14

    Tbl("ArtikelNr", 0) = "MAT-ANT-00104-A":  Tbl("Bezeichnung", 0) = "Dilithium-Kristall Klasse 9":       Tbl("Preis", 0) = 1499.9
    Tbl("ArtikelNr", 1) = "MAT-ANT-00218-B":  Tbl("Bezeichnung", 1) = "Warp-Spule Typ-VII":                Tbl("Preis", 1) = 890.5
    Tbl("ArtikelNr", 2) = "MAT-ANT-00309-A":  Tbl("Bezeichnung", 2) = "Magnetischer Eindämmungsinjektor":  Tbl("Preis", 2) = 1850#
    Tbl("ArtikelNr", 3) = "MAT-ANT-00412-A":  Tbl("Bezeichnung", 3) = "Plasmastrom-Regelventil":           Tbl("Preis", 3) = 420.75
    Tbl("ArtikelNr", 4) = "MAT-EDV-00401-A":  Tbl("Bezeichnung", 4) = "Isolinearer Datenchip (Optisch)":   Tbl("Preis", 4) = 120#
    Tbl("ArtikelNr", 5) = "MAT-EDV-00522-B":  Tbl("Bezeichnung", 5) = "Bio-Neurales Gel-Pack Submodul":    Tbl("Preis", 5) = 680#
    Tbl("ArtikelNr", 6) = "MAT-EDV-00615-A":  Tbl("Bezeichnung", 6) = "Subraum-Transceiver-Subprozessor":  Tbl("Preis", 6) = 940.25
    Tbl("ArtikelNr", 7) = "MAT-TAK-00912-C":  Tbl("Bezeichnung", 7) = "Quantentorpedo-Gefechtskopf":       Tbl("Preis", 7) = 2450#
    Tbl("ArtikelNr", 8) = "MAT-TAK-00945-B":  Tbl("Bezeichnung", 8) = "Phaser-Emitter-Segment Typ-XII":    Tbl("Preis", 8) = 2190#
    Tbl("ArtikelNr", 9) = "MAT-SIC-00305-A":  Tbl("Bezeichnung", 9) = "Typ-2-Handphaser":                  Tbl("Preis", 9) = 399.9
    Tbl("ArtikelNr", 10) = "MAT-SIC-00318-B": Tbl("Bezeichnung", 10) = "Trikorder Standardausführung VII": Tbl("Preis", 10) = 540#
    Tbl("ArtikelNr", 11) = "MAT-SCH-00701-A": Tbl("Bezeichnung", 11) = "Deflektor-Schild-Emittergitter":   Tbl("Preis", 11) = 1620#
    Tbl("ArtikelNr", 12) = "MAT-STR-00810-A": Tbl("Bezeichnung", 12) = "Duranium-Hüllenpanzer-Segment":    Tbl("Preis", 12) = 780.4
    Tbl("ArtikelNr", 13) = "MAT-VER-00190-A": Tbl("Bezeichnung", 13) = "Replikator-Materiekonverter":      Tbl("Preis", 13) = 1150#
    Tbl("ArtikelNr", 14) = "MAT-MED-00250-A": Tbl("Bezeichnung", 14) = "Dermal-Regenerator Feldmedizin":   Tbl("Preis", 14) = 310.5


    ' 6. Alle Datensätze in einer Transaktion nach Access schreiben
    StartZeit = Timer
    Tbl.Insert "Artikel"
    EndZeit = Timer
    Debug.Print "Dauer: " & Format(EndZeit - StartZeit, "0.000") & " Sekunden"

    Debug.Print "Tabelle 'Artikel' mit " & (Tbl.ImaxRow + 1) & " Datensätzen erstellt!"
End Sub

Sub Test()
    Dim SqlTable As New cPySqlTable
    Dim I As Long
    
    SqlTable.Append "ArtikelNr"
    SqlTable.Append "Bezeichnung"
    
    SqlTable.GetSelect "Artikel"
    
    For I = 0 To SqlTable.ImaxRow
        Debug.Print SqlTable("ArtikelNr", I) & vbTab & SqlTable("Bezeichnung", I)
    Next I
    
End Sub

Sub Test2()
    Dim SqlTable As New cPySqlTable
    Dim rs As DAO.Recordset
    Dim I As Long
    
    Set rs = DBEngine(0)(0).OpenRecordset("SELECT * FROM Artikel;", dbOpenDynaset, dbSeeChanges)
    
    SqlTable.ReadRowsNoNameInit rs
    
    For I = 0 To SqlTable.ImaxRow
        Debug.Print SqlTable("ArtikelNr", I) & vbTab & SqlTable("Bezeichnung", I)
    Next I
    
End Sub













