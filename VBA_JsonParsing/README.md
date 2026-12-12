# 🚀 pyVBA – Native JSON Parser for VBA (Python-Style)

This project brings an elegant, fully native JSON parsing experience in true Python dictionary and list style directly into your VBA projects!  
Thanks to the combination of the `clsJson` parser and the flexible `cPyDicList` data container, you can read, modify, and export deeply nested JSON objects without unreadable code. The solution works completely platform-independent out of the box on **Windows and macOS** (no external DLL installations or references required).

---

## 📺 YouTube Video

In the accompanying video, I show the tool in live action, explaining the recursive functionality and how to read and write nested JSON structures in VBA using a complex Star Trek scenario!  
👉 **Watch the full video here:**  
https://www.youtube.com/watch?v=v8NZg7K8Q8Y

---

## 🛠️ Features

* **True Bracket Chaining:** Query and modify nested JSON paths directly on your `clsJson` instance via `JsonParser("Key")("SubKey")` – completely without `.JsonObjekt` or the annoying `.Value` syntax!
* **Automatic Typing:** The parser automatically detects objects, arrays, strings, numbers, booleans, and `null` values.
* **Python-Style Array Handling:** When reading and extending JSON arrays, no key is required – access is handled cleanly via the index `ValueIndex(i)`.
* **True UTF-8 Saving:** The built-in `.Save` method automatically strips out the annoying Byte Order Marks (BOM), ensuring a clean UTF-8 file without data clutter lands on your hard drive (includes native Mac support).

---

## 💻 Code Examples

### 1. Parsing & Reading Nested Values
Thanks to the default property (`VB_UserMemId = 0`), you can access nested keys directly via parentheses:

    Sub ReadJsonExample()
        Dim JsonParser As New clsJson
        Dim JsonText As String
        
        JsonText = "{""foederation"":""Vereinigte Foederation der Planeten"",""sternzeit_aktuell"":47634.4,""alarm_stufe_rot"":true,""flaggschiff"":{""name"":""USS Enterprise"",""registrierung"":""NCC-1701-D"",""antrieb"":{""geschwindigkeit_max"":9.6}}}"
        
        ' Parse the JSON string
        JsonParser.Parse JsonText
        
        ' Direct access without .JsonObjekt or .Value
        Debug.Print "Federation: " & JsonParser("foederation")
        Debug.Print "Red Alert:  " & JsonParser("alarm_stufe_rot")
        Debug.Print "Ship Name:  " & JsonParser("flaggschiff")("name")
        Debug.Print "Max Warp:   " & JsonParser("flaggschiff")("antrieb")("geschwindigkeit_max")
    End Sub

### 2. Working with JSON Arrays (Looping & Appending)
Arrays can be iterated over using `.Imax` and `.ValueIndex(i)`, and extended dynamically with `.Append`:

    Sub ArrayJsonExample()
        Dim JsonParser As New clsJson
        Dim JsonText As String
        Dim i As Long
        
        JsonText = "{""aktive_flotte"":[{""name"":""USS Defiant"",""registrierung"":""NX-74205"",""tarnvorrichtung"":true},{""name"":""USS Voyager"",""registrierung"":""NCC-74656"",""tarnvorrichtung"":false}]}"
        JsonParser.Parse JsonText
        
        ' Add a new ship object to the "aktive_flotte" array
        JsonParser("aktive_flotte").Append "", New cPyDicList
        JsonParser("aktive_flotte").LastValue.MyTyp = JsonParser.setObjectString
        JsonParser("aktive_flotte").LastValue.Append "name", "USS Prometheus"
        JsonParser("aktive_flotte").LastValue.Append "registrierung", "NX-59650"
        JsonParser("aktive_flotte").LastValue.Append "tarnvorrichtung", False
        
        ' Loop through all items in the array
        For i = 0 To JsonParser("aktive_flotte").Imax
            Debug.Print "Ship " & (i + 1) & ": " & _
                        JsonParser("aktive_flotte").ValueIndex(i)("name") & _
                        " (" & JsonParser("aktive_flotte").ValueIndex(i)("registrierung") & ")"
        Next i
    End Sub
	
### 3. Modifying Values, Exporting & Saving as Clean UTF-8
Update existing values directly, convert your structure back into a JSON string, or save it as a BOM-free UTF-8 file:

    Sub ExportJsonExample()
        Dim JsonParser As New clsJson
        
        ' Create new JSON from scratch (JsonObjekt is initialized automatically)
        JsonParser.JsonObjekt.Append "captain", "Jean-Luc Picard"
        JsonParser.JsonObjekt.Append "active", True
        
        ' Update an existing key directly via bracket syntax
        JsonParser("captain") = "William T. Riker"
        
        ' Output as JSON string in Immediate Window
        Debug.Print JsonParser.ToJson
        
        ' Save as clean UTF-8 without BOM (works on Windows & macOS)
        JsonParser.Save "C:\Path\To\Your\File.json"
    End Sub

---

## ⚠️ Important Note on Importing!

To activate the elegant bracket queries without needing `.Value`, you **cannot** simply copy and paste the raw code text!  
You must import the two class files into your project using the VBA Editor via **`File ➔ Import File...`**, otherwise the hidden VBA attributes (`VB_UserMemId = 0`) will be lost.

---

## 💾 Files Included in the Repository

* **`clsJson.cls`** – The core class for recursive analysis, bracket access, and exporting JSON structures.
* **`cPyDicList.cls`** – The underlying data structure combining Python-style dictionaries and lists.
* **`Sternenflotte.xlsm`** – The ready-to-use workbook including the full Star Trek test code for immediate testing.

---

## 📄 License

This project is licensed under the **MIT License** – free to use for both private and commercial purposes.

> *“Software is structure, not syntax, so that Picard knows what Kirk did, even though Kirk has been dead for a long time.”* 🚀
