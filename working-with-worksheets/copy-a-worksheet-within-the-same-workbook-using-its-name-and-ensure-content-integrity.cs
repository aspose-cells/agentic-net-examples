using System;
using System.Drawing;
using Aspose.Cells;

namespace WorksheetCopyDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the default first worksheet
                Workbook workbook = new Workbook();
                Worksheet sourceSheet = workbook.Worksheets[0];
                sourceSheet.Name = "SourceSheet";

                // Populate the source worksheet with sample data, formulas and formatting
                Cells srcCells = sourceSheet.Cells;
                srcCells["A1"].PutValue("Item");
                srcCells["B1"].PutValue("Price");
                srcCells["A2"].PutValue("Apple");
                srcCells["B2"].PutValue(2.5);
                srcCells["A3"].PutValue("Orange");
                srcCells["B3"].PutValue(1.8);
                srcCells["A4"].PutValue("Total:");
                srcCells["B4"].Formula = "=SUM(B2:B3)";

                // Apply simple formatting to demonstrate that formatting is also copied
                Style headerStyle = workbook.CreateStyle();
                headerStyle.Font.IsBold = true;
                headerStyle.ForegroundColor = Color.LightGray;
                headerStyle.Pattern = BackgroundType.Solid;
                srcCells["A1"].SetStyle(headerStyle);
                srcCells["B1"].SetStyle(headerStyle);

                // Calculate formulas so that the result is stored
                workbook.CalculateFormula();

                // Copy the worksheet within the same workbook using its name
                int copiedIndex = workbook.Worksheets.AddCopy("SourceSheet");
                Worksheet copiedSheet = workbook.Worksheets[copiedIndex];
                copiedSheet.Name = "CopiedSheet";

                // Verify content integrity between source and copied worksheets
                bool integrityOk = VerifyWorksheetIntegrity(sourceSheet, copiedSheet);
                Console.WriteLine(integrityOk
                    ? "Integrity check passed: the copied worksheet matches the source."
                    : "Integrity check FAILED: differences were found between source and copied worksheets.");

                // Save the workbook to disk
                string outputPath = "WorksheetCopyDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Compares two worksheets cell by cell to ensure that values, formulas and styles are identical.
        /// </summary>
        /// <param name="original">The original worksheet.</param>
        /// <param name="copy">The copied worksheet.</param>
        /// <returns>True if all compared aspects are identical; otherwise false.</returns>
        private static bool VerifyWorksheetIntegrity(Worksheet original, Worksheet copy)
        {
            try
            {
                Cells origCells = original.Cells;
                Cells copyCells = copy.Cells;

                // Determine the used range based on the original sheet
                int maxRow = origCells.MaxDataRow;
                int maxCol = origCells.MaxDataColumn;

                for (int row = 0; row <= maxRow; row++)
                {
                    for (int col = 0; col <= maxCol; col++)
                    {
                        Cell origCell = origCells[row, col];
                        Cell copyCell = copyCells[row, col];

                        // Compare cell types (value, formula, etc.)
                        if (origCell.Type != copyCell.Type)
                        {
                            Console.WriteLine($"Type mismatch at {CellIndexToName(row, col)}: original={origCell.Type}, copy={copyCell.Type}");
                            return false;
                        }

                        // Compare formulas and calculated values
                        if (origCell.IsFormula)
                        {
                            if (origCell.Formula != copyCell.Formula)
                            {
                                Console.WriteLine($"Formula mismatch at {CellIndexToName(row, col)}: original='{origCell.Formula}', copy='{copyCell.Formula}'");
                                return false;
                            }
                            if (!object.Equals(origCell.Value, copyCell.Value))
                            {
                                Console.WriteLine($"Calculated value mismatch at {CellIndexToName(row, col)}: original={origCell.Value}, copy={copyCell.Value}");
                                return false;
                            }
                        }
                        else
                        {
                            if (!object.Equals(origCell.Value, copyCell.Value))
                            {
                                Console.WriteLine($"Value mismatch at {CellIndexToName(row, col)}: original={origCell.Value}, copy={copyCell.Value}");
                                return false;
                            }
                        }

                        // Compare basic style attributes (font boldness and background color as an example)
                        Style origStyle = origCell.GetStyle();
                        Style copyStyle = copyCell.GetStyle();

                        if (origStyle.Font.IsBold != copyStyle.Font.IsBold ||
                            origStyle.ForegroundColor != copyStyle.ForegroundColor ||
                            origStyle.Pattern != copyStyle.Pattern)
                        {
                            Console.WriteLine($"Style mismatch at {CellIndexToName(row, col)}.");
                            return false;
                        }
                    }
                }

                // All compared cells matched
                return true;
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Integrity verification error: {ex.Message}");
                return false;
            }
        }

        /// <summary>
        /// Helper to convert zero‑based row/column indices to an Excel‑style address (e.g., A1).
        /// </summary>
        private static string CellIndexToName(int row, int column)
        {
            return CellsHelper.CellIndexToName(row, column);
        }
    }
}