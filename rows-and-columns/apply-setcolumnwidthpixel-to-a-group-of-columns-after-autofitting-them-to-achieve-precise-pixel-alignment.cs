// Title: How to auto‑fit columns and then set exact pixel width with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells set column width in pixels after AutoFitColumn | How to apply SetColumnWidthPixel to a range of columns in Aspose.Cells | AutoFitColumn then enforce exact pixel width for Excel columns using Aspose.Cells .NET | Example of fixing column pixel width after auto‑fit with Aspose.Cells C# | Set precise pixel width for multiple columns in an XLSX file using Aspose.Cells
// Tags: SetColumnWidthPixel multiple columns | pixel‑perfect column width Aspose.Cells | auto‑fit then fixed pixel width Excel .NET | C# precise column sizing with SetColumnWidthPixel | Excel column width adjustment using Aspose.Cells API

using System;
using System.IO;
using Aspose.Cells;

namespace SetColumnWidthPixelDemo
{
    // The sample creates a workbook, fills three columns with data, auto‑fits columns 0‑2, and then forces each column to a fixed width of 150 pixels using Cells.SetColumnWidthPixel, finally saving the file as an XLSX workbook.
    class Program
    {
        static void Main()
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a sample workbook and populate it with data.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "DemoData";

                // Header row
                sheet.Cells["A1"].PutValue("Product");
                sheet.Cells["B1"].PutValue("Description");
                sheet.Cells["C1"].PutValue("Price");

                // Sample rows
                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["B2"].PutValue("Fresh red apple from the orchard");
                sheet.Cells["C2"].PutValue(1.25);

                sheet.Cells["A3"].PutValue("Laptop");
                sheet.Cells["B3"].PutValue("High‑performance laptop with 16GB RAM, 512GB SSD, and a 15‑inch display");
                sheet.Cells["C3"].PutValue(1299.99);

                sheet.Cells["A4"].PutValue("Book");
                sheet.Cells["B4"].PutValue("A very long book title that exceeds normal column width and needs wrapping");
                sheet.Cells["C4"].PutValue(23.5);

                // -----------------------------------------------------------------
                // 2. Auto‑fit the columns that contain data (0‑based indices).
                // -----------------------------------------------------------------
                for (int col = 0; col <= 2; col++)
                {
                    sheet.AutoFitColumn(col);
                }

                // -----------------------------------------------------------------
                // 3. Apply precise pixel widths after auto‑fitting.
                // -----------------------------------------------------------------
                const int desiredPixelWidth = 150; // adjust as needed
                for (int col = 0; col <= 2; col++)
                {
                    // SetColumnWidthPixel is available on the Cells collection.
                    sheet.Cells.SetColumnWidthPixel(col, desiredPixelWidth);
                }

                // -----------------------------------------------------------------
                // 4. Save the final workbook with the exact column pixel alignment.
                // -----------------------------------------------------------------
                const string outputFile = "DemoWithPixelAlignedColumns.xlsx";

                // Ensure we don't overwrite an existing file unintentionally.
                if (File.Exists(outputFile))
                {
                    File.Delete(outputFile);
                }

                workbook.Save(outputFile, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputFile}'.");
                Console.WriteLine($"Columns 0‑2 now have a precise width of {desiredPixelWidth} pixels each.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}
