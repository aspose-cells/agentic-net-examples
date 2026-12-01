// Title: Protect an Excel worksheet with Aspose.Cells in C# while allowing edits only in the named range EditableSection
// Common Searches: Aspose.Cells C# protect worksheet but keep range EditableSection editable | C# code to allow editing of specific cells in a protected Excel sheet using Aspose.Cells | Set AllowEditRange for A2:B10 while protecting the whole sheet with Aspose.Cells | Protect Excel worksheet with password and define an editable named range in C# | Aspose.Cells example for worksheet protection with an editable range
// Tags: Aspose.Cells worksheet protection C# | AllowEditRange API Aspose.Cells | editable named range Excel Aspose.Cells | protect Excel sheet except specific cells C# | password protected editable range Aspose.Cells

using System;
using Aspose.Cells;

// The sample creates a workbook, defines cells A2:B10 as the named range "EditableSection", adds an AllowEditRange with an optional password, protects the entire worksheet using all protection types, and saves the file as ProtectedWithEditableSection.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "DataSheet";

            // Populate some sample data
            sheet.Cells["A1"].PutValue("Header1");
            sheet.Cells["B1"].PutValue("Header2");
            for (int i = 2; i <= 20; i++)
            {
                sheet.Cells[i - 1, 0].PutValue($"Item {i - 1}");
                sheet.Cells[i - 1, 1].PutValue(i * 10);
            }

            // Define the editable range "EditableSection" (cells A2:B10)
            int startRow = 1;      // zero‑based index (row 2)
            int startColumn = 0;   // column A
            int totalRows = 9;     // rows 2‑10 inclusive
            int totalColumns = 2;  // columns A‑B

            // Create a Range object to obtain the address string (requires the Cells collection)
            Aspose.Cells.Range range = new Aspose.Cells.Range(startRow, startColumn, totalRows, totalColumns, sheet.Cells);
            string rangeAddress = range.RefersTo; // e.g. $A$2:$B$10

            // (Optional) Add a named range to the workbook – not required for protection
            // workbook.Names.Add("EditableSection", $"={sheet.Name}!{rangeAddress}");

            // Add an AllowEditRange for the same area
            int editRangeIndex = sheet.AllowEditRanges.Add("EditableSection", startRow, startColumn, totalRows, totalColumns);
            ProtectedRange editRange = sheet.AllowEditRanges[editRangeIndex];
            editRange.Password = "EditPwd123";   // optional password for the editable range

            // Protect the worksheet (all protection types)
            sheet.Protect(ProtectionType.All);

            // Save the workbook
            string outFile = "ProtectedWithEditableSection.xlsx";
            workbook.Save(outFile, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{outFile}'. Worksheet is protected; only the range 'EditableSection' is editable.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("Error: " + ex.Message);
        }
    }
}
