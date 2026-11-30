# pyVBA – Python-Style XML Parsing, Excel & SQL Tables, and Data Structures in Native VBA

A lightweight, blazing-fast, and zero-dependency VBA framework that brings the elegant syntax of Python dictionaries, `xmltodict` parsing, `pandas`-style Excel and SQL/Access table manipulation, automated Git/SVN source code syncing, and dynamic data structures directly into Visual Basic for Applications (VBA).

---

## 📂 Repository Structure

The architecture of this repository is designed to separate **universal core VBA modules** from **application-specific extensions** and real-world orchestration examples:

### ⚙️ Core Framework (Root Directory)
The component files located directly in the root directory are **universal** and can be imported into any VBA host application (Excel, Word, Access, PowerPoint, etc.):
* **`cPyDicList.cls`**: The main data container mimicking Python's hybrid dictionary/list structures. Supports advanced indexing, sequence preservation, and safe-lookup comfort methods.
* **`cPyXmltodict.cls`**: The highly optimized XML parsing engine replicating the exact behavior of Python's `xmltodict` library using native OS document object models.
* **`cPySimpleObject.cls`**: A universal variant vessel utilizing a default member ID pointer (`VB_UserMemId = 0`) to handle primitive data and complex references uniformly.
* **`clsJson.cls`**: The universal core JSON processing module.
* **`cVBA_ImportExport.cls`**: Automated source code exporter and hybrid importer (`.bas`, `.cls`, `.frm`) for clean Git and SVN version control across Excel, Word, and Access – including zero-config Windows folder shortcut (`src.lnk`) and OneDrive support.
* **`cPySqlTable.cls`**: High-speed, zero-reference SQL and MS Access table wrapper built on top of `cPyDicList`, featuring Pandas-style cell indexing (`Table("Column", Row)`), bulk `GetRows` reading, transaction-safe batch `Insert`, and dynamic query/table execution across Access, Excel, and Word.

### 🔌 Application-Specific Extensions
These subfolders contain specialized classes tailored strictly for the object models of their respective Microsoft Office host applications:
* 📂 **`Word/`**: Contains `cPyWordTable.cls` and `cPyBookmark.cls` to map parsed XML/JSON data structures natively onto Word text grids and document bookmarks via inline markup.
* 📂 **`Excel/`**: Contains `cPyExcelTable.cls` as well as tools, worksheet handlers, and data structures tailored exclusively for high-speed Excel automation.
* 📂 **`Access/`**: Contains database-handling classes and tools tailored for Microsoft Access and SQL automation.

### 🔬 Practical Examples & Showcases
These directories contain implementation examples, test procedures, and specific showcase files featured in video tutorials:
* 📂 **`pySqlTable/`**: The Python Pandas-style SQL & MS Access table showcase (`cPySqlTable.cls`), demonstrating automatic SQL query generation (`GetSelect`, `GetSelectNoNameInit`, `Insert`, `Update`, `Delete`, `CreateTable`, `DeleteTable`, `RunQuery`), transaction-safe batch inserts, and direct zero-copy Excel-to-Access pipelines across Access, Excel, and Word.
* 📂 **`pyExcelTable/`**: The Python Pandas-style Excel table showcase (`cPyExcelTable.cls`), demonstrating high-speed in-memory table processing (50,000 cells in ~1.18 seconds) and SAP XML-to-Excel workflows.
* 📂 **`VBA_ImportExport/`**: Automated VBA source code synchronization showcase (`cVBA_ImportExport.cls` & `Develop.bas`), demonstrating how to extract and re-import Office VBA projects into plain-text Git or SVN repositories while preserving hidden attributes (`VB_UserMemId = 0`).
* 📂 **`VBA_XmlParsing/`**: The complete parsing showcase (SAP IDoc files, XRechnung 3.0 e-invoices, and dynamic template rendering).
* 📂 **`VBA_JsonParsing/`**: Comprehensive code samples and test cases for working with structured JSON data payloads.
* 📂 **`Python-dic-list-stile-in-vba/`**: The benchmark test field showcasing performance scripts handling over 1,000,000 dictionary elements in under 0.5 seconds.

---

## 📺 Video Tutorials & Demos

Step-by-step video tutorials demonstrating the entire `pyVBA` ecosystem in action are available on YouTube (**[Franz Hardinger @FranzH85](https://youtube.com/playlist?list=PLN2DwyVDu0Tg&si=cEfDaajWDr00PRsW)**):

* 🗄️ **SQL & MS Access (`cPySqlTable`):** Excel, Access & SQL in VBA im PYTHON PANDAS-Style! *(New)*
* 🔄 **Git & SVN Sync (`cVBA_ImportExport`):** VBA Code mit Git & SVN versionieren wie ein PROFI! (Automatischer Import & Export)
* 🐼 **Excel Tables (`cPyExcelTable`):** Excel VBA im PYTHON PANDAS-Style! (10x schneller als normale Schleifen)
* 📝 **Word Tables & Bookmarks (`cPyWordTable` & `cPyBookmark`):** VBA Word Tabellen & Bookmarks formatieren wie in PYTHON!
* 🐍 **XML Parsing (`cPyXmltodict`):** VBA XML parsen wie in PYTHON! (xmltodict für Excel & Word)
* 📦 **JSON Parsing (`clsJson`):** VBA JSON Parsing im Python-Style: Verschachtelte Daten genial einfach auslesen!
* ⚙️ **Core Data Structure (`cPyDicList`):** Python Dic List in VBA: cPyDicList

---

## 🛠️ Critical Installation Instructions

### ⚠️ Importing Class Files Correctly
To achieve true Python bracket-chaining without appending `.Value` explicitly on every call, the properties within the core data classes implement hidden default member attributes (`VB_UserMemId = 0`). **Because the MS Office VBA Editor masks these flags, you must import the native `.cls` files using the editor's import interface:**

1. Clone or download this repository to your local drive.
2. Open your VBA Editor (`Alt + F11`) in any Office host application.
3. Go to **File** -> **Import File...** (`Ctrl + M`) and import the required core files directly.

### Environment Reference (Windows Only)
* **For `cPySqlTable.cls` & `cPyExcelTable.cls`:** **No VBA References required!** Both classes run completely natively via Late Binding (`DAO.DBEngine.120` for SQL/Access) out-of-the-box in Access, Excel, and Word.
* **For `cPyXmltodict.cls`:** **No VBA References required!** Uses native Late Binding (`MSXML2.DOMDocument.6.0` and `ADODB.Stream`) out-of-the-box.
* **For `cVBA_ImportExport.cls`:** No VBA References are required (uses Late Binding), but you must enable **"Trust access to the VBA project object model"** once under **File** -> **Options** -> **Trust Center** -> **Trust Center Settings** -> **Macro Settings**.

*(Note: The ADODB binary stream engine utilized for clean UTF-8 file exporting uses Late-Binding within the source code and does not require an explicit library reference in the menu!)*

---

## 🖖 Star Trek Rationale
> *"Software is structure, not syntax – so that Picard knows what Kirk did, even though Kirk has been dead for a long time."*

---

## 📄 License

This framework is licensed under the **MIT License**. You are completely free to fork, modify, share, and embed these components into private or commercial macro projects.
