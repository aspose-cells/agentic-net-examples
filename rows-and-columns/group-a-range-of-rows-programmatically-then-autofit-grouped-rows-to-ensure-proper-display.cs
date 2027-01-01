// Title: How to programmatically group rows and auto‑fit their height with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# group rows and keep them visible | C# auto fit row height after grouping rows using Aspose.Cells | How to use Cells.GroupRows method in Aspose.Cells for .NET | AutoFitRows for a specific row range in Aspose.Cells C# example | Saving grouped rows to an XLSX file with Aspose.Cells
// Tags: Cells.GroupRows C# Aspose.Cells | AutoFitRows specific range Aspose.Cells | group rows without hiding Aspose.Cells | AutoFitRows method for grouped rows Aspose.Cells | save workbook as XLSX Aspose.Cells

using System;
using Aspose.Cells;

namespace AsposeCellsRowGroupingDemo
{
    // The example creates a workbook, fills rows 1‑10 with sample data, groups rows 2‑6 using Cells.GroupRows while keeping them visible, auto‑fits the height of those grouped rows with AutoFitRows, auto‑fits all columns, and saves the result as GroupedRowsDemo.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook (or load an existing one)
                Workbook workbook = new Workbook(); // creates a workbook with one default worksheet

                // 2. Get reference to the first worksheet
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "SampleData";

                // 3. Populate some sample data (rows 0 to 9)
                sheet.Cells["A1"].PutValue("ID");
                sheet.Cells["B1"].PutValue("Name");
                sheet.Cells["C1"].PutValue("Score");

                for (int i = 0; i < 10; i++)
                {
                    int row = i + 1; // data starts from row index 1 (second row)
                    sheet.Cells[row, 0].PutValue(i + 1);                     // ID
                    sheet.Cells[row, 1].PutValue($"Student {i + 1}");       // Name
                    sheet.Cells[row, 2].PutValue(50 + i * 5);               // Score
                }

                // 4. Group rows 2 through 6 (zero‑based indices 1‑5)
                //    The third parameter indicates whether the grouped rows are hidden.
                int firstRowToGroup = 1;   // second row in the sheet
                int lastRowToGroup = 5;    // sixth row in the sheet
                bool hideGroupedRows = false; // keep them visible

                // Use Cells.GroupRows – the Worksheet class does not expose this method directly.
                sheet.Cells.GroupRows(firstRowToGroup, lastRowToGroup, hideGroupedRows);

                // 5. Auto‑fit the grouped rows so their height matches the content.
                sheet.AutoFitRows(firstRowToGroup, lastRowToGroup);

                // 6. (Optional) Auto‑fit all columns for better appearance
                sheet.AutoFitColumns();

                // 7. Save the workbook to disk
                string outputPath = "GroupedRowsDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Rows 2‑6 are grouped and auto‑fitted.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
