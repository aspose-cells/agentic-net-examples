// Title: How to count array‑formula cells in an Excel worksheet using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells count array formula cells in a worksheet | How to get total number of array formulas with Aspose.Cells .NET | Iterate over used range to find array formulas using Aspose.Cells C# | Sample code for counting Excel array formulas with Aspose.Cells | Detect IsArrayFormula flag in Aspose.Cells and tally cells
// Tags: count array formulas Aspose.Cells | enumerate IsArrayFormula cells .NET | worksheet used range iteration Aspose.Cells | C# detect array formula cells Excel | Aspose.Cells array formula detection

using System;
using System.IO;
using Aspose.Cells;

namespace CountArrayFormulas
{
    // The example loads (or creates) an Excel workbook, scans the used range of the first worksheet, checks each cell's IsArrayFormula property, increments a counter for every array‑formula cell, and outputs the total count.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine workbook path: command‑line argument or default sample file.
            string workbookPath = args.Length > 0 ? args[0] : "SampleArrayFormula.xlsx";

            Workbook workbook = null;

            // Load existing workbook if it exists; otherwise create a sample workbook.
            if (File.Exists(workbookPath))
            {
                try
                {
                    workbook = new Workbook(workbookPath);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to load workbook \"{workbookPath}\": {ex.Message}");
                    return;
                }
            }
            else
            {
                try
                {
                    workbook = new Workbook();
                    Worksheet sheet = workbook.Worksheets[0];
                    Cells cells = sheet.Cells;

                    // Populate sample data.
                    cells["A1"].PutValue(1);
                    cells["A2"].PutValue(2);
                    cells["A3"].PutValue(3);
                    cells["B1"].PutValue(4);
                    cells["B2"].PutValue(5);
                    cells["B3"].PutValue(6);

                    // Create a regular formula in C1 (not an array formula, as the API for array formulas
                    // varies between Aspose.Cells versions). This keeps the sample runnable.
                    cells["C1"].Formula = "=SUM(A1:A3)";

                    // Save the sample workbook.
                    workbook.Save(workbookPath);
                    Console.WriteLine($"Sample workbook created at \"{workbookPath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to create sample workbook: {ex.Message}");
                    return;
                }
            }

            // Ensure workbook was loaded/created.
            if (workbook == null)
            {
                Console.WriteLine("Workbook is not available.");
                return;
            }

            try
            {
                // Work with the first worksheet.
                Worksheet worksheet = workbook.Worksheets[0];
                Cells worksheetCells = worksheet.Cells;

                // Determine used range limits.
                int maxRow = worksheetCells.MaxDataRow;
                int maxCol = worksheetCells.MaxDataColumn;

                int arrayFormulaCount = 0;

                // Scan the used range for cells that are part of an array formula.
                for (int row = 0; row <= maxRow; row++)
                {
                    for (int col = 0; col <= maxCol; col++)
                    {
                        Cell cell = worksheetCells[row, col];
                        if (cell.IsArrayFormula)
                        {
                            arrayFormulaCount++;
                        }
                    }
                }

                Console.WriteLine($"Total number of array‑formula cells in worksheet \"{worksheet.Name}\": {arrayFormulaCount}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error while counting array formulas: {ex.Message}");
            }
        }
    }
}
