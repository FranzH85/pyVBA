# pyVBA – Python-Style SQL & MS Access Tables in Native VBA

A lightweight, blazing-fast, and zero-dependency VBA framework that brings the clean table syntax of **Python Pandas** directly to SQL and Microsoft Access databases – across **Access, Excel, and Word**.

**Inspired by Python's `pandas` library and modern SQL-to-JSON wrappers**, **`cPySqlTable`** eliminates slow DAO recordset loops (`Do Until rs.EOF ... rs.MoveNext`) and manual library reference headaches. Read entire database tables into memory in a single `GetRows` burst, manipulate columns and rows with readable Python-like bracket syntax, push thousands of rows back inside a single transaction, or export queries directly to **JSON** and **XML**.

---

## 📺 Video Tutorial & Demos

Want to see `cPySqlTable` in action? Watch the full step-by-step walkthrough (importing `.cls` files, Excel-to-Access pipelines, dynamic table creation, and `GetSelectNoNameInit` with Access queries) on YouTube:

* ▶️ **Watch the Video Tutorial:** [Excel, Access & SQL in VBA im PYTHON PANDAS-Style! 🐼](https://www.youtube.com/watch?v=cgcxhpGalf4)
* 📺 **More VBA & Python-Style Tutorials:** [Full pyVBA YouTube Playlist (@FranzH85)](https://youtube.com/playlist?list=PLN2DwyVDu0Tg&si=_lYNrALOap-WIVuY)

---

## 🧭 Which Method Should I Use? (Quick Overview)

| Method | Column Setup Required? | Best For... |
| :--- | :--- | :--- |
| **`GetSelect`** | Yes (`Table.Append "Col"`) | Fast reading/editing of specific columns via `Table("Col", Row)` |
| **`GetSelectNoNameInit`** | No (auto-detects fields) | Quick `SELECT *` queries when you don't want to define columns manually |
| **`GetSelectToJsonStruct`** | Optional (`SELECT *` if empty) | Exporting schema (`columns` with data types) + `rows` directly to `clsJson` / Web-UIs |
| **`GetSelectToXmlAttributesStruct`** | Optional (`SELECT *` if empty) | Mapping database rows directly into `<tag attr="..." />` XML elements via `cPyXmltodict` |

---

## 🚀 Key Features & Highlights

* **Zero-Reference Cross-Host Architecture:** Uses pure Late Binding (`DAO.DBEngine.120`) with native DAO constants – runs out-of-the-box in **MS Access, Excel, and Word** without setting a single VBA Reference (`Tools -> References`).
* **High-Speed In-Memory Reading (`GetSelect` / `ReadRows`):** Loads entire SQL queries into RAM in one go via `rs.GetRows` – no slow record-by-record cursor movement.
* **Intuitive Python Bracket Syntax:** Read and write cell values directly via column name and 0-based row index without `.Value`: `SqlTab("ArtikelNr", I)` or `SqlTab("Preis", I) = 19.99`.
* **Transaction-Safe Batch Inserts (`Insert`):** Pre-maps column indices (`NameRevI`) and wraps all `rs.AddNew` / `rs.Update` operations inside a single `BeginTrans` / `CommitTrans` block with automatic `Rollback` on error.
* **Full Table Lifecycle Management (Cross-Host):** Create and drop native Access tables (`CreateTable`, `DeleteTable`), update records (`Update`), or wipe table contents (`Delete`) – both directly inside Access and remotely from Excel or Word via `DbPath_` (`.accdb` / `.mdb`).
* **Stored Access Queries & Parameters (`RunQuery`):** Execute saved Access action queries directly from Access, Excel, or Word – including clean parameter passing via `cPyDicList`.
* **Zero-Copy Interchangeability (`Excel` ↔ `Access` ↔ `XML` ↔ `JSON`):** Because all `pyVBA` classes share the exact same underlying `cPyDicList` memory structure, you can plug tables directly between Excel, Access, XML, and JSON with a single `Set` statement (`Set Json.JsonObjekt = SqlTab.SqlTable`).
* **Direct SQL-to-JSON Export (`GetSelectToJsonStruct` / `ReadRowsToJsonStruct`):** Converts SQL queries into a ready-to-use JSON structure containing `columns` metadata (with automatic field type mapping: `boolean`, `number`, `date`, `text`, `binary`) and `rows` – ideal for REST APIs, JavaScript frontends, or clean UTF-8 file exports via `clsJson`.
* **Direct SQL-to-XML Attribute Export (`GetSelectToXmlAttributesStruct` / `ReadRowsToXmlAttributesStruct`):** Queries SQL tables (specific columns or `SELECT *` if no columns were appended) and maps records directly into a nested `cPyDicList` attribute structure compatible with `cPyXmltodict`.

---

## 📦 Core Component Classes

1. **`cPySqlTable`**: The main SQL and Access table wrapper (`GetSelect`, `GetSelectNoNameInit`, `GetSelectToJsonStruct`, `GetSelectToXmlAttributesStruct`, `ReadRows`, `ReadRowsNoNameInit`, `ReadRowsToJsonStruct`, `ReadRowsToXmlAttributesStruct`, `Insert`, `Update`, `Delete`, `CreateTable`, `DeleteTable`, `RunQuery`, `DeleteColumn`).
2. **`cPyDicList`**: The underlying data container that combines Python's dictionaries and lists, enabling fast column and row management across the entire `pyVBA` ecosystem.

---

## 🛠️ Critical Installation Instructions

### ⚠️ Importing Class Files Correctly!
To use true Python syntax without constantly appending `.Value` (e.g., `SqlTab("Column", 0)` instead of `SqlTab.Value("Column", 0)`), the properties in `cPySqlTable` and `cPyDicList` implement hidden VBA attributes (`Attribute Value.VB_UserMemId = 0`). **Because the MS Office VBA Editor strips these attributes when copying text, you must import the `.cls` files directly:**

1. Download the `.cls` files from this repository.
2. Open the VBA Editor (`Alt + F11`) in Access, Excel, or Word and go to **File** -> **Import File...** (`Ctrl + M`).
3. Import `cPySqlTable.cls` and `cPyDicList.cls`. *(For Excel, XML, or JSON pipelines, also import `cPyExcelTable.cls`, `cPyXmltodict.cls`, `cPySimpleObject.cls`, or `clsJson.cls`)*.

### Required References
* **None!** **`cPySqlTable`** runs completely natively via Late Binding (`DAO.DBEngine.120`) in Access, Excel, and Word.

---


## 💻 Real-World Examples

### 1. Create an Access Table & Batch-Insert Rows in One Transaction

    Sub Access_Tabelle_Erstellen_Und_Fuellen()
        Dim SqlTab As New cPySqlTable

        ' Define columns (ColumnType: 0 = Text, 1 = Number)
        SqlTab.Append "ArtikelNr", , 0
        SqlTab.Append "Bezeichnung", , 0
        SqlTab.Append "Preis", , 1

        ' Create native Access table with AutoNumber primary key (ID)
        SqlTab.CreateTable "Artikel", True

        ' Reserve 2 rows in RAM (Index 0 and 1) and assign values Python-style
        SqlTab.SetNewMaxIndex 1

        SqlTab("ArtikelNr", 0) = "MAT-ANT-00104-A"
        SqlTab("Bezeichnung", 0) = "Dilithium-Kristall Klasse 9"
        SqlTab("Preis", 0) = 1499.9

        SqlTab("ArtikelNr", 1) = "MAT-ANT-00218-B"
        SqlTab("Bezeichnung", 1) = "Warp-Spule Typ-VII"
        SqlTab("Preis", 1) = 890.5

        ' Push all rows into Access inside a single transaction
        SqlTab.Insert "Artikel"
    End Sub

### 2. Query Data & Execute Saved Access Parameter Queries (Access, Excel & Word!)

    Sub Daten_Laden_Und_Abfrage_Ausfuehren()
        Dim SqlTab As New cPySqlTable
        Dim Params As New cPyDicList
        Dim I As Long

        ' Define columns to fetch
        SqlTab.Append "ArtikelNr"
        SqlTab.Append "Bezeichnung"
        SqlTab.Append "Preis", , 1

        ' Load records into RAM (omit DbPath_ inside Access, or pass path from Excel/Word)
        SqlTab.GetSelect "Artikel", "Preis > 500", False, "ArtikelNr", "C:\Data\Backend.accdb"

        For I = 0 To SqlTab.ImaxRow
            Debug.Print SqlTab("ArtikelNr", I) & " -> " & SqlTab("Preis", I) & " EUR"
        Next I

        ' Execute a saved Access parameter query remotely from Excel/Word
        Params.Append "MinPreis", 2000
        SqlTab.RunQuery "qryTeureArtikelArchivieren", Params, "C:\Data\Backend.accdb"
    End Sub

### 3. Direct Pipeline: Excel Table -> Create Table -> Access Database

    Sub Excel_To_Access_Pipeline()
        Dim XlsTab As New cPyExcelTable
        Dim SqlTab As New cPySqlTable
        Dim DbPath As String

        DbPath = "C:\Data\Backend.accdb"

        ' 1. Read Excel range into RAM
        XlsTab.TableRangeToEnd ThisWorkbook.Sheets("Import").Range("A1")

        ' 2. Plug directly into cPySqlTable (zero data copying!)
        Set SqlTab.SqlTable = XlsTab.ExcelTable

        ' 3. Map Excel headers to Access field names & drop unused columns
        SqlTab.ColumnName(0) = "ArtikelNr"
        SqlTab.ColumnName(1) = "Preis"
        SqlTab.DeleteColumn "Bemerkung"

        ' 4. Dynamically create the table in the external Access DB & insert all rows
        SqlTab.CreateTable "Artikel", True, DbPath
        SqlTab.Insert "Artikel", DbPath
    End Sub

### 4. Direct SQL-to-XML Pipeline (`GetSelectToXmlAttributesStruct`)
Query records directly into an XML-ready `cPyDicList` attribute structure and serialize them with `cPyXmltodict` *(if no columns are appended beforehand, `SELECT *` is used automatically)*:

    Sub SQL_To_XML_Attributes()
        Dim Table As New cPySqlTable
        Dim xml As New cPyXmltodict

        ' 1. Optional: Define specific columns that will become XML attributes (omit for SELECT *)
        Table.Append "fn"
        Table.Append "text"

        ' 2. Query data and map each row to a <tbl ... /> element structure
        Table.GetSelectToXmlAttributesStruct "tbl", "tbl_fundef", "lc_id = 'ÖBB 5045'"

        ' 3. Plug directly into cPyXmltodict (zero data copying!) and generate XML
        Set xml.XmlObjekt = Table.SqlTable

        Debug.Print xml.toXml
    End Sub

**Output:**

    <tbl fn="..." text="..." />
    <tbl fn="..." text="..." />

### 5. Direct SQL-to-JSON Pipeline (`GetSelectToJsonStruct`)
Query SQL tables directly into a structured JSON object containing `columns` metadata (with auto-detected types: `boolean`, `number`, `date`, `text`, `binary`) and `rows`, then serialize or save as clean UTF-8 via `clsJson`:

    Sub SQL_To_JSON_Pipeline()
        Dim SqlTable As New cPySqlTable
        Dim Json As New clsJson

        ' 1. Optional: Append specific columns (or omit to fetch all columns via SELECT *)
        SqlTable.Append "ArtikelNr"
        SqlTable.Append "Bezeichnung"
        SqlTable.Append "Preis"

        ' 2. Query data and build the JSON-ready columns & rows structure
        SqlTable.GetSelectToJsonStruct "Artikel", "Preis > 500", False, "ArtikelNr"

        ' 3. Plug directly into clsJson (zero data copying!) and export
        Set Json.JsonObjekt = SqlTable.SqlTable

        Debug.Print Json.ToJson
        Json.Save CurrentProject.Path & "\Artikel.json"
    End Sub

**Output:**

    {"columns":[{"field":"ArtikelNr","headerName":"ArtikelNr","type":"text","editable":true,"width":150},{"field":"Bezeichnung","headerName":"Bezeichnung","type":"text","editable":true,"width":150},{"field":"Preis","headerName":"Preis","type":"number","editable":true,"width":150}],"rows":[{"ArtikelNr":"MAT-ANT-00104-A","Bezeichnung":"Dilithium-Kristall Klasse 9","Preis":1499.9},...]}

---

## 🖖 Star Trek Rationale
> *"Software is structure, not syntax – so that Picard knows what Kirk did, even though Kirk has been dead for a long time."*

---

## 📄 License

This framework is licensed under the **MIT License**. Feel free to use, fork, alter, and embed these classes into private or commercial macro projects.
