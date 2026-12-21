// Title: Copy an Excel range to a new workbook and strip all formulas, leaving only static values with Aspose.Cells for .NET (C#)
// Common Searches: how to copy a range from one Excel file to another and keep only values using Aspose.Cells C# | Aspose.Cells C# remove formulas after copying a worksheet range | convert copied Excel formulas to constants with Aspose.Cells .NET | copy A1:D4 range to new workbook and replace formulas with values in C# | Aspose.Cells example for copying range and eliminating formulas
// Tags: Aspose.Cells transfer data between workbooks | Aspose.Cells replace formulas with static values | Aspose.Cells PasteOptions PasteType.All usage | Aspose.Cells iterate cells to clear formulas | Aspose.Cells verify no formulas remain

using System;
using System.IO;
using Aspose.Cells;

namespace CopyRangeAndRemoveFormulas
{
    // The sample program creates a source workbook (if missing), defines the A1:D4 range, and copies it to a new workbook using PasteOptions with PasteType.All. It then iterates over each cell in the destination range, detects formula cells, captures their calculated values, writes those values back, and clears the formulas. Finally, the destination workbook is saved and a verification loop confirms that no formulas remain.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for the source and destination workbooks
            string sourcePath = "source.xlsx";
            string destinationPath = "destination.xlsx";

            try
            {
                // ------------------------------------------------------------
                // Step 1: Ensure a source workbook exists.
                // If it does not exist, create a sample workbook with data
                // and formulas to demonstrate the copy operation.
                // ------------------------------------------------------------
                if (!File.Exists(sourcePath))
                {
                    Console.WriteLine($"Source file \"{sourcePath}\" not found. Creating a sample workbook...");

                    Workbook sampleSource = new Workbook();
                    Worksheet srcSheet = sampleSource.Worksheets[0];
                    Cells srcCells = srcSheet.Cells;

                    // Populate sample data
                    srcCells["A1"].PutValue("Item");
                    srcCells["B1"].PutValue("Quantity");
                    srcCells["C1"].PutValue("Unit Price");
                    srcCells["D1"].PutValue("Total");

                    srcCells["A2"].PutValue("Apple");
                    srcCells["B2"].PutValue(10);
                    srcCells["C2"].PutValue(0.5);
                    srcCells["D2"].Formula = "=B2*C2";

                    srcCells["A3"].PutValue("Banana");
                    srcCells["B3"].PutValue(5);
                    srcCells["C3"].PutValue(0.8);
                    srcCells["D3"].Formula = "=B3*C3";

                    // Add a summary formula
                    srcCells["D4"].Formula = "=SUM(D2:D3)";

                    // Save the sample source workbook
                    sampleSource.Save(sourcePath);
                    Console.WriteLine($"Sample source workbook created at \"{sourcePath}\".");
                }

                // ------------------------------------------------------------
                // Step 2: Load the source workbook and define the range to copy.
                // ------------------------------------------------------------
                Workbook sourceWorkbook = new Workbook(sourcePath);
                Worksheet sourceWorksheet = sourceWorkbook.Worksheets[0];
                Cells sourceCells = sourceWorksheet.Cells;

                // Define the source range (including headers and data)
                string sourceRangeAddress = "A1:D4";
                Aspose.Cells.Range sourceRange = sourceCells.CreateRange(sourceRangeAddress);
                Console.WriteLine($"Source range \"{sourceRangeAddress}\" loaded with {sourceRange.RowCount} rows and {sourceRange.ColumnCount} columns.");

                // ------------------------------------------------------------
                // Step 3: Create a new workbook that will receive the copied range.
                // ------------------------------------------------------------
                Workbook destinationWorkbook = new Workbook(); // default workbook with one worksheet
                Worksheet destWorksheet = destinationWorkbook.Worksheets[0];
                Cells destCells = destWorksheet.Cells;

                // Define the destination range. We'll start at A1 in the new sheet.
                string destRangeAddress = "A1:D4";
                Aspose.Cells.Range destRange = destCells.CreateRange(destRangeAddress);

                // ------------------------------------------------------------
                // Step 4: Copy the range from source to destination.
                // ------------------------------------------------------------
                PasteOptions pasteOptions = new PasteOptions
                {
                    // Copy everything (values, formulas, formatting, etc.)
                    PasteType = PasteType.All
                };

                try
                {
                    destRange.Copy(sourceRange, pasteOptions);
                    Console.WriteLine("Range copied from source to destination workbook (including formulas).");
                }
                catch (Exception copyEx)
                {
                    Console.WriteLine("Error during range copy:");
                    Console.WriteLine(copyEx.Message);
                    throw;
                }

                // ------------------------------------------------------------
                // Step 5: Remove all formulas from the destination range,
                // leaving only static values.
                // ------------------------------------------------------------
                for (int row = 0; row < destRange.RowCount; row++)
                {
                    for (int col = 0; col < destRange.ColumnCount; col++)
                    {
                        int destRow = destRange.FirstRow + row;
                        int destCol = destRange.FirstColumn + col;
                        Cell cell = destCells[destRow, destCol];

                        if (cell.IsFormula)
                        {
                            // Preserve the calculated value and replace the formula.
                            object calculatedValue = cell.Value;
                            cell.PutValue(calculatedValue);
                            cell.Formula = string.Empty;
                        }
                    }
                }
                Console.WriteLine("All formulas have been removed from the destination range, leaving static values only.");

                // ------------------------------------------------------------
                // Step 6: Save the destination workbook.
                // ------------------------------------------------------------
                destinationWorkbook.Save(destinationPath);
                Console.WriteLine($"Destination workbook saved as \"{destinationPath}\".");

                // ------------------------------------------------------------
                // Optional: Verify that no formulas remain.
                // ------------------------------------------------------------
                bool anyFormulasLeft = false;
                foreach (Cell cell in destRange)
                {
                    if (cell.IsFormula)
                    {
                        anyFormulasLeft = true;
                        break;
                    }
                }

                Console.WriteLine(anyFormulasLeft
                    ? "Warning: Some formulas were still detected in the destination workbook."
                    : "Verification passed: No formulas remain in the destination workbook.");
            }
            catch (Exception ex)
            {
                // Any unexpected errors are reported here.
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
