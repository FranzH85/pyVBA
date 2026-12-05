# pyVBA – Python-Style XML Parsing & Data Structures in Native VBA

A lightweight, blazing-fast, and zero-dependency VBA framework that brings the elegant syntax of Python dictionaries and dynamic XML parsing directly into Visual Basic for Applications (VBA).

📺 **Watch the full tutorial on YouTube:** [VBA XML parsen wie in PYTHON! 🐍 (xmltodict für Excel & Word)](https://www.youtube.com/watch?v=DABjl62x0bY)

**Inspired by Python's popular `xmltodict` library**, this framework allows you to work with XML files as if they were native hierarchical dictionaries. Unlike traditional, nested MSXML traversal methods or the native `Scripting.Dictionary`, **pyVBA** preserves element sequences, handles complex XML attributes dynamically, and allows intuitive bracket-chaining. It operates natively on both Windows and macOS without external library installations.

---

## 🚀 Key Features Demonstrated in the Video

* **Pythonic `xmltodict` Syntax:** Just like in Python, access deeply nested data trees instantly using standard parentheses: `pyXml.XmlObjekt("MATMAS05")("IDOC")("EDI_DC40")("TABNAM")`.
* **Dynamic XML Attribute Access:** Query or overwrite node metadata and attributes (e.g., `<TaxAmount currencyID="EUR">` or `SEGMENT="1"`) seamlessly via the dedicated `.MyTyp` property slot.
* **Smart Sequence Arrays (`getListByKey`):** Extract and manipulate repeating XML segments (such as SAP IDoc segments or XRechnung invoice line items) into iterable collection lists while maintaining strict element ordering.
* **Instant IntelliSense Autocompletion:** Utilize the `DebugPrintKeyConst` utility to automatically generate fully typed VBA string constants from any parsed XML file—converting XML colons (`invoice:Invoice`) into safe VBA underscores (`xml_invoice_Invoice`) for full autocomplete support.
* **Template-Driven XML Exporting:** Dynamically swap out placeholders within structured XML templates via code and export fully valid UTF-8 strings into files using raw binary streams—eliminating trailing BOM issues.
* **Direct XML-to-Table Conversion (`GetXmlAttributesToTableStruct`):** Flatten repeating XML elements with attributes directly into a tabular `cPyDicList` structure—making parsed XML data immediately compatible with `cPySqlTable` and `cPyExcelTable` without manual loops.

---

## ⚡ Why `cPyXmltodict` Beats Standard `xmltodict` for Business XMLs

While inspired by Python's `xmltodict`, `cPyXmltodict` solves three major pain points of dictionary-based XML parsers—making it ideal for strict XSD schemas like **XRechnung 3.0**, **ZUGFeRD**, and **SAP IDocs**:

- **100% Sequence-Preserving:** Unlike Python's `xmltodict` (which groups same-named tags into lists and can scramble mixed sibling order on export), every node stays in its exact original document order.
- **Clean Attribute Separation:** Node text stays directly accessible (`node("Price")`), while attributes live safely in `.MyTyp("currencyID")`—preventing unexpected data type changes when an attribute is added.
- **Non-Destructive Node Removal:** Set any key to `VBA_ElementDelete` (`"VBA_ElementDelete"`) and `toXmlFile` skips it cleanly during export without rebuilding arrays.

---

## 📦 Core Component Classes

1. **`cPyDicList`**: The main data container mimicking Python's dictionary/list hybrids. Features advanced index manipulation, sequential safe-guarding, and comfort methods like `GetDefault`, `Pop`, and `getListByKey`.
2. **`cPyXmltodict`**: The XML engine converting DOM structures into native objects with seamless file I/O and table conversion (`Parse`, `ParseFile`, `toXml`, `toXmlFile`, `CreateXmlNode`, `GetXmlAttributesToTableStruct`). **Inspired by Python's `xmltodict.parse()`, engineered for strict XSD sequence preservation.**
3. **`cPySimpleObject`**: A universal variant vehicle utilizing a default member ID pointer (`VB_UserMemId = 0`) to handle primitive data types and deep sub-object assignments uniformly within bracket sequences.

---

## 🛠️ Critical Installation Instructions

### ⚠️ Importing Class Files Correctly
To achieve true Python bracket-chaining without appending `.Value` explicitly on every call, properties within `cPyDicList` and `cPySimpleObject` implement hidden attributes. **Because the MS Office VBA Editor masks these flags, you must import the native `.cls` files directly into your project:**

1. Clone or download the `.cls` files from this repository.
2. In the VBA Editor (`Alt + F11`), go to **File** -> **Import File...** (`Ctrl + M`).
3. Import `cPyDicList.cls`, `cPyXmltodict.cls`, and `cPySimpleObject.cls`.

### Zero-Reference Plug & Play (Windows Only)
Both the native XML parser (`MSXML2.DOMDocument.6.0`) and the clean UTF-8 exporter (`ADODB.Stream`) are implemented via **Late-Binding** within the source code. **No manual references** need to be enabled under **Tools** -> **References**—everything works right out of the box after importing the `.cls` files!


## 🧩 Dynamic Node Injection (`CreateXmlNode`)
The framework features a powerful utility called `CreateXmlNode`. This function allows you to parse string fragments on-the-fly and inject them directly into your existing object tree as either nested structures or raw value containers—without needing to manually instantiate sub-classes.

```vba
Sub YouTube_Demo_CreateXmlNode()
    Dim XmlString As String
    Dim xml As New cPyXmltodict
    
    ' A dynamic XML string (e.g., freshly fetched from a web API)
    XmlString = "<WarpAntrieb Typ='Klasse 9'><Status>Bereit</Status><Energie>100</Energie></WarpAntrieb>"
    
    ' Parse the base structure
    xml.Parse XmlString
    
    ' Dynamically inject a complex XML sub-node structure
    xml.XmlObjekt("WarpAntrieb").Append "Data", xml.CreateXmlNode("<maxWarp>9.999</maxWarp>")
    
    ' Dynamically inject a primitive text node container
    xml.XmlObjekt("WarpAntrieb").Append "CurrentWarp", xml.CreateXmlNode("7")
    
    ' --- Elegant Python-Style Access ---
    Debug.Print "Antriebs-Status: " & xml.XmlObjekt("WarpAntrieb")("Status")      ' Output: Bereit
    Debug.Print "Energie-Level:  " & xml.XmlObjekt("WarpAntrieb")("Energie")     ' Output: 100
    Debug.Print "maxWarp:        " & xml.XmlObjekt("WarpAntrieb")("Data")("maxWarp") ' Output: 9.999
    Debug.Print "CurrentWarp:    " & xml.XmlObjekt("WarpAntrieb")("CurrentWarp") ' Output: 7
    
    ' Access attributes directly from metadata slots
    Debug.Print "Spezifikation:  " & xml.XmlObjekt("WarpAntrieb").MyTyp("Typ")      ' Output: Klasse 9
End Sub
```

---

## 📊 XML-to-Table Pipeline (`GetXmlAttributesToTableStruct`)
Need to import XML attribute lists directly into a database or Excel sheet? `GetXmlAttributesToTableStruct` extracts all attributes from a collection of XML elements and converts them into a flat, column-based `cPyDicList` table structure—ready to be plugged straight into `cPySqlTable` or `cPyExcelTable` with zero copying:

```vba
Sub XML_Attributes_To_SQL_Table()
    Dim xml As New cPyXmltodict
    Dim SqlTab As New cPySqlTable

    ' 1. Parse XML containing repeating elements with attributes
    xml.Parse "<root><tbl fn='1' text='Abfahrt'/><tbl fn='2' text='Ankunft'/></root>"

    ' 2. Convert element attributes directly into a tabular cPyDicList structure
    '    (Pass a specific sub-node like xml.XmlObjekt("root"), or omit to use the root)
    Set SqlTab.SqlTable = xml.GetXmlAttributesToTableStruct(xml.XmlObjekt("root"))

    ' 3. Access values Python-style or push directly into MS Access
    Debug.Print SqlTab("fn", 0) & ": " & SqlTab("text", 0)   ' Output: 1: Abfahrt
    SqlTab.Insert "tbl_fundef"
End Sub
```

---

## 💻 Real-World Implementation (Word Ribbon Integration)

As shown in the second half of the channel video, the framework maps standard-compliant electronic invoice fields (**XRechnung 3.0 / ZUGFeRD / UBL Schema**) straight onto Microsoft Word Document structures using custom wrappers like `cPyBookmark` and `cPyWordTable`.

### Safeguarding Object References (The Pointer Rule)
When appending templates in a loop to add rows or line items dynamically, **pyVBA** strictly adheres to Python's instantiation rules. Always append the clean class template to the container object *first*, and then query `.LastValue` to fill fields:

```vba
' ❌ WRONG: Will overwrite all prior elements due to sharing the same pointer reference
For i = 1 To InvoiceItems
    Set MyLineItem = GetInvoiceLineXML
    MyLineItem("cbc:ID") = i
    eRechnungDetails.Append "cac:InvoiceLine", MyLineItem
Next i

'  CORRECT: Safely appends an independent instance every time
For i = 1 To InvoiceItems
    eRechnungDetails.Append "cac:InvoiceLine", GetInvoiceLineXML
    eRechnungDetails.LastValue("cbc:ID") = i
    eRechnungDetails.LastValue("cac:Item")("cbc:Name") = "Warp Drive System Class 9"
Next i
```

---

## 🖖 Star Trek Rationale
> *"Software is structure, not syntax – so that Picard knows what Kirk did, even though Kirk has been dead for a long time."*

---

## 📄 License

This framework is licensed under the **MIT License**. Feel free to use, fork, alter, and embed these classes into private or commercial macro projects.
