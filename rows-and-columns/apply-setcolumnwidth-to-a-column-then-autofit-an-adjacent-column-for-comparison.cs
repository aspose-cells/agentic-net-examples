// Title: How to use SetColumnWidth for one column and AutoFitColumn for an adjacent column with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set column width to a specific value and auto‑fit another column | C# example of fixing column width using SetColumnWidth then auto‑fit next column with Aspose.Cells | compare fixed column width and auto‑fit column in an Excel workbook using Aspose.Cells .NET | retrieve column widths after applying SetColumnWidth and AutoFitColumn in Aspose.Cells | save Excel file after adjusting column widths with SetColumnWidth and AutoFitColumn in C#
// Tags: SetColumnWidth method Aspose.Cells .NET | AutoFitColumn method Aspose.Cells .NET | fixed vs auto‑fit column widths Aspose.Cells | get column width after AutoFitColumn Aspose.Cells | save workbook after column width changes Aspose.Cells

using System;
using Aspose.Cells;

// The sample creates a workbook, writes short text to column A and longer text to column B, sets column A to a fixed width of 15 characters with SetColumnWidth, auto‑fits column B with AutoFitColumn, outputs both column widths, and saves the result as SetColumnWidth_AutoFit_Comparison.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Create a new workbook and get the first worksheet.
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // -----------------------------------------------------------------
            // 2. Fill column A (index 0) with short values.
            // -----------------------------------------------------------------
            sheet.Cells["A1"].PutValue("Short");
            sheet.Cells["A2"].PutValue("Data");
            sheet.Cells["A3"].PutValue("Demo");

            // -----------------------------------------------------------------
            // 3. Fill column B (index 1) with longer values that will require
            //    more space when auto‑fit is applied.
            // -----------------------------------------------------------------
            sheet.Cells["B1"].PutValue(
                "This is a considerably longer piece of text that should cause the column to expand when auto‑fit is applied.");
            sheet.Cells["B2"].PutValue(
                "Another long text entry for column B to demonstrate auto‑fit behavior.");
            sheet.Cells["B3"].PutValue("Short");

            // -----------------------------------------------------------------
            // 4. Apply a fixed width to column A using SetColumnWidth.
            //    Width is measured in characters of the default font.
            // -----------------------------------------------------------------
            // Signature: public void SetColumnWidth(int column, double width)
            sheet.Cells.SetColumnWidth(0, 15); // Column A (index 0) set to 15 characters

            // -----------------------------------------------------------------
            // 5. Auto‑fit column B based on its content.
            // -----------------------------------------------------------------
            // Signature: public void AutoFitColumn(int columnIndex)
            sheet.AutoFitColumn(1); // Column B (index 1)

            // -----------------------------------------------------------------
            // 6. Output the resulting column widths for verification.
            // -----------------------------------------------------------------
            Console.WriteLine($"Column A width (fixed)   : {sheet.Cells.GetColumnWidth(0)}");
            Console.WriteLine($"Column B width (auto‑fit): {sheet.Cells.GetColumnWidth(1)}");

            // -----------------------------------------------------------------
            // 7. Save the workbook to disk.
            // -----------------------------------------------------------------
            string outFile = "SetColumnWidth_AutoFit_Comparison.xlsx";
            workbook.Save(outFile, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to \"{outFile}\"");
        }
        catch (Exception ex)
        {
            // Any unexpected error will be reported here.
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}
