// Title: Export a workbook to CSV with empty cells and blank rows preserved using Aspose.Cells in C#
// Common Searches: C# Aspose.Cells export to CSV keep empty cells as empty strings | How to retain blank rows when saving a workbook as CSV with Aspose.Cells | Using TxtSaveOptions KeepSeparatorsForBlankRow for CSV output in .NET | Define export area to maintain column count in Aspose.Cells CSV export
// Tags: Aspose.Cells preserve empty cells CSV | TxtSaveOptions KeepSeparatorsForBlankRow usage | CellArea based CSV export Aspose.Cells | retain blank rows in CSV output | C# maintain column alignment in CSV

using System;
using System.IO;
using Aspose.Cells;

namespace ExportWorkbookToCsv
{
    // The example creates a workbook with intentional empty cells and a completely blank row, configures TxtSaveOptions (including KeepSeparatorsForBlankRow and a defined CellArea) to ensure commas are written for missing values and blank rows are kept, and saves the sheet as a CSV file. The resulting CSV maintains the original column count and represents empty cells as empty strings.
    class Program
    {
        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // 1. Create a sample workbook with some empty cells
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Header row
            cells["A1"].PutValue("Header1");
            cells["B1"].PutValue("Header2");
            cells["C1"].PutValue("Header3");

            // Data rows with intentional empty cells
            cells["A2"].PutValue("Row1Col1");   // B2 left empty
            cells["C2"].PutValue("Row1Col3");

            cells["A3"].PutValue("Row2Col1");
            cells["B3"].PutValue("Row2Col2");   // C3 left empty

            // Completely empty row (row 4)
            // No values are set for D4 etc.

            // -----------------------------------------------------------------
            // 2. Configure TxtSaveOptions to preserve empty cells
            // -----------------------------------------------------------------
            TxtSaveOptions saveOptions = new TxtSaveOptions(SaveFormat.Csv)
            {
                // Ensure commas are written for empty cells inside a row
                // (Aspose.Cells does this by default for interior empty cells)

                // Keep separators for completely blank rows so the row is not omitted
                KeepSeparatorsForBlankRow = true,

                // Export only the active sheet (default, but set explicitly for clarity)
                ExportAllSheets = false,

                // Define the exact area to export so trailing empty columns are kept
                ExportArea = new CellArea
                {
                    StartRow = 0,      // first row (0‑based)
                    EndRow = 3,        // include the empty row (row index 3)
                    StartColumn = 0,   // first column (A)
                    EndColumn = 2      // up to column C (ensure three columns)
                },

                // Use standard comma separator
                Separator = ',',
                SeparatorString = ","
            };

            // -----------------------------------------------------------------
            // 3. Save the workbook as CSV
            // -----------------------------------------------------------------
            string outputPath = "ExportedWorkbook.csv";
            workbook.Save(outputPath, saveOptions);
            Console.WriteLine($"Workbook exported to CSV at: {Path.GetFullPath(outputPath)}");

            // -----------------------------------------------------------------
            // 4. Read back the CSV and display its content to verify empty cells
            // -----------------------------------------------------------------
            Console.WriteLine("\n--- CSV Content ---");
            string csvContent = File.ReadAllText(outputPath);
            Console.WriteLine(csvContent);
        }
    }
}
