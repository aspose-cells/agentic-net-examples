// Title: Copy a selected cell range from an Excel workbook to a CSV file while preserving commas, quotes and line breaks using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells export B2:D4 range to CSV with commas and quotes preserved | How to save a specific Excel range as CSV using TxtSaveOptions in Aspose.Cells | Aspose.Cells copy range to new workbook then save as CSV with text qualifiers | Export part of an .xlsx sheet to CSV with custom delimiter in C# | Preserve embedded quotes and line breaks when converting Excel range to CSV using Aspose.Cells
// Tags: Aspose.Cells range copy to CSV | TxtSaveOptions CSV delimiter Aspose.Cells | export selected Excel cells as CSV C# | preserve text qualifiers CSV Aspose.Cells | copy worksheet range to new workbook Aspose.Cells

using System;
using System.IO;
using System.Text;
using Aspose.Cells;

// The example loads an Excel workbook, defines a B2:D4 range, copies that range into a new workbook, and saves the new workbook as a CSV file using TxtSaveOptions with a comma separator and UTF‑8 encoding. Aspose.Cells automatically adds text qualifiers, ensuring commas, quotes, and line breaks inside cell values are correctly escaped in the exported CSV.
class Program
{
    static void Main()
    {
        // Paths for the source workbook and the resulting CSV file
        string sourcePath = "SourceWorkbook.xlsx";
        string csvPath = "RangeExport.csv";

        try
        {
            // ------------------------------------------------------------
            // 1. Ensure a source workbook exists (create a sample if missing)
            // ------------------------------------------------------------
            if (!File.Exists(sourcePath))
            {
                CreateSampleWorkbook(sourcePath);
                Console.WriteLine($"Sample workbook created at '{sourcePath}'.");
            }

            // ------------------------------------------------------------
            // 2. Load the source workbook
            // ------------------------------------------------------------
            Workbook srcWb = new Workbook(sourcePath);
            Worksheet srcWs = srcWb.Worksheets[0];

            // ------------------------------------------------------------
            // 3. Define the range to copy (example: B2:D4)
            // ------------------------------------------------------------
            // Cell indexes are zero‑based: Row 1 = B2, Column 1 = B
            int startRow = 1;      // B2
            int startColumn = 1;   // column B
            int endRow = 3;        // row 4 (index 3)
            int endColumn = 3;     // column D (index 3)

            int rowCount = endRow - startRow + 1;
            int columnCount = endColumn - startColumn + 1;

            // ------------------------------------------------------------
            // 4. Copy the defined range into a new workbook
            // ------------------------------------------------------------
            Workbook destWb = new Workbook(); // contains a default worksheet
            Worksheet destWs = destWb.Worksheets[0];

            // Create source and destination ranges and copy data (preserves values, formulas and formatting)
            Aspose.Cells.Range srcRange = srcWs.Cells.CreateRange(startRow, startColumn, rowCount, columnCount);
            Aspose.Cells.Range destRange = destWs.Cells.CreateRange(0, 0, rowCount, columnCount);
            srcRange.Copy(destRange);

            // ------------------------------------------------------------
            // 5. Save the destination workbook as CSV while preserving delimiters
            //    and text qualifiers.
            // ------------------------------------------------------------
            TxtSaveOptions saveOptions = new TxtSaveOptions(SaveFormat.Csv)
            {
                Separator = ',',                     // Use comma as delimiter
                Encoding = Encoding.UTF8
                // Aspose.Cells automatically adds text qualifiers when needed.
            };

            destWb.Save(csvPath, saveOptions);
            Console.WriteLine($"Range successfully exported to CSV file '{csvPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }

    private static void CreateSampleWorkbook(string filePath)
    {
        try
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];

            // Header row
            ws.Cells["A1"].PutValue("ID");
            ws.Cells["B1"].PutValue("Description");
            ws.Cells["C1"].PutValue("Notes");
            ws.Cells["D1"].PutValue("Amount");

            // Data rows with commas and quotes
            ws.Cells["A2"].PutValue(1);
            ws.Cells["B2"].PutValue("Widget, small");               // comma inside text
            ws.Cells["C2"].PutValue("He said \"Hello\"");           // embedded quote
            ws.Cells["D2"].PutValue(12.5);

            ws.Cells["A3"].PutValue(2);
            ws.Cells["B3"].PutValue("Gadget \"Pro\", deluxe");      // quote and comma
            ws.Cells["C3"].PutValue("New line\nin notes");          // line break
            ws.Cells["D3"].PutValue(99.99);

            ws.Cells["A4"].PutValue(3);
            ws.Cells["B4"].PutValue("SimpleItem");
            ws.Cells["C4"].PutValue("No special chars");
            ws.Cells["D4"].PutValue(0);

            wb.Save(filePath);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to create sample workbook: {ex.Message}");
        }
    }
}
