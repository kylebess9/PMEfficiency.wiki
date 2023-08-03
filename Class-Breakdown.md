## ExcelFileHandler.cs

The excel file handler class is responsible for handling excel file operations like opening, closing, and reading from excel files.

### Local Variables

* xlAPP - The base excel application object which emulates the excel application (being pulled from Microsoft.Office.Interop.Excel)
* wb - The excel workbook object which represents the file being opened (being pulled from Microsoft.Office.Interop.Excel)
* ws - The excel worksheet object which holds the first worksheet available in the workbook (being pulled from Microsoft.Office.Interop.Excel)
* range - The range object represents the data from the WS object (being pulled from Microsoft.Office.Interop.Excel)
* path - string