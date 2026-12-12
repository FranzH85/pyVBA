Attribute VB_Name = "Develop"
Option Explicit

Sub TestNeuesJsonInEinerZeile()
    Dim JsonParser As New clsJson
    Dim JsonText As String
    Dim i As Long
    
    ' Der komplette JSON-String in einer einzigen, sauberen Zeile abgelegt
    JsonText = "{""foederation"":""Vereinigte Foederation der Planeten"",""sternzeit_aktuell"":47634.4,""alarm_stufe_rot"":true,""diplomatischer_status"":null,""flaggschiff"":{""name"":""USS Enterprise"",""registrierung"":""NCC-1701-D"",""klasse"":""Galaxy-Klasse"",""status"":""Aktiv"",""besatzung"":1014,""antrieb"":{""typ"":""Warp-Antrieb"",""kern"":""M/AM-Reaktor (Materie/Antimaterie)"",""geschwindigkeit_max"":9.6,""taktischer_status"":""Online""},""fuehrung"":{""captain"":""Jean-Luc Picard"",""erster_offizier"":""William T. Riker"",""chefingenieur"":""Geordi La Forge""}},""aktive_flotte"":[{""name"":""USS Defiant"",""registrierung"":""NX-74205"",""antrieb_typ"":""Quanten-Warp"",""tarnvorrichtung"":true},{""name"":""USS Voyager"",""registrierung"":""NCC-74656"",""antrieb_typ"":""Klassischer Warp"",""tarnvorrichtung"":false}]}"
               
    ' Den JSON-String parsen
    JsonParser.Parse JsonText
    
    ' Daten direkt im Python-Stil (ohne .JsonObjekt) ausgeben
    Debug.Print "=== BASIS DATEN ==="
    Debug.Print "Föderation:      " & JsonParser("foederation")
    Debug.Print "Alarm Stufe Rot: " & JsonParser("alarm_stufe_rot")
    Debug.Print "M/AM-Geschw.:    " & JsonParser("flaggschiff")("antrieb")("geschwindigkeit_max")
    Debug.Print ""
    
    Debug.Print "=== FLAGGSCHIFF DETAILS ==="
    Debug.Print "Klasse:          " & JsonParser("flaggschiff")("klasse")
    Debug.Print "Besatzung:       " & JsonParser("flaggschiff")("besatzung")
    Debug.Print "Captain:         " & JsonParser("flaggschiff")("fuehrung")("captain")
    Debug.Print ""
    
    ' Bestehenden Wert direkt über Klammer-Syntax ändern
    JsonParser("flaggschiff")("status") = "Auf Mission"
    
    ' Neues Schiff zur aktiven Flotte (Array) hinzufügen
    JsonParser("aktive_flotte").Append "", New cPyDicList
    JsonParser("aktive_flotte").LastValue.MyTyp = JsonParser.setObjectString
    JsonParser("aktive_flotte").LastValue.Append "name", "USS Prometheus"
    JsonParser("aktive_flotte").LastValue.Append "registrierung", "NX-59650"
    JsonParser("aktive_flotte").LastValue.Append "antrieb_typ", "3a Warp-Himmelsführungssystem"
    JsonParser("aktive_flotte").LastValue.Append "tarnvorrichtung", False
    
    ' Die For-Schleife für die aktive Flotte
    Debug.Print "=== AKTIVE FLOTTE ==="
    For i = 0 To JsonParser("aktive_flotte").Imax
        Debug.Print "Schiff " & (i + 1) & ":"
        Debug.Print "  Name:     " & JsonParser("aktive_flotte").ValueIndex(i)("name")
        Debug.Print "  Reg.-Nr.: " & JsonParser("aktive_flotte").ValueIndex(i)("registrierung")
        Debug.Print "  Tarnung:  " & JsonParser("aktive_flotte").ValueIndex(i)("tarnvorrichtung")
        Debug.Print "----------------------------------------"
    Next i
    
    ' Komplettes JSON wieder als String ausgeben
    Debug.Print JsonParser.ToJson
    
    ' Plattformunabhängig im Ordner der Arbeitsmappe als UTF-8 ohne BOM speichern
    JsonParser.Save ThisWorkbook.Path & Application.PathSeparator & "Test.json"
End Sub
