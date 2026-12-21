// Title: Synchronize modified cells, formulas, and styles from one Excel worksheet to another using Aspose.Cells for .NET
// Common Searches: how to copy only changed cells from one worksheet to another with Aspose.Cells C# | Aspose.Cells C# iterate used range and update target workbook when cell values differ | copy formulas and cell formatting between Excel files using Aspose.Cells .NET | detect and sync modified rows in two Excel worksheets with Aspose.Cells | C# program to synchronize cell values and styles between source and target workbooks
// Tags: synchronize worksheet cells Aspose.Cells | copy cell formulas and formatting Aspose.Cells | iterate used range cells Aspose.Cells | compare cell values Aspose.Cells | update target workbook Aspose.Cells

using System;
using Aspose.Cells;

namespace WorksheetSync
{
    // The example loads a source and a target workbook, selects their first worksheets, and determines the source sheet's used range. It then iterates each cell in that range, compares values and formulas, and when differences are found copies the source value or formula, transfers the cell's style, and counts the updates. Finally, the modified target workbook is saved and the number of synchronized cells is reported.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths to the source and target Excel files.
            // Adjust these paths as needed for your environment.
            string sourcePath = "source.xlsx";
            string targetPath = "target.xlsx";
            string outputPath = "target_synced.xlsx";

            // Load workbooks.
            Workbook sourceWorkbook;
            Workbook targetWorkbook;
            try
            {
                sourceWorkbook = new Workbook(sourcePath);
                targetWorkbook = new Workbook(targetPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error loading workbooks: {ex.Message}");
                return;
            }

            // Assume we are synchronizing the first worksheet of each workbook.
            Worksheet sourceSheet = sourceWorkbook.Worksheets[0];
            Worksheet targetSheet = targetWorkbook.Worksheets[0];

            // Determine the maximum used rows and columns in the source sheet.
            // This ensures we only iterate over cells that actually contain data.
            int maxRow = sourceSheet.Cells.MaxDataRow;
            int maxColumn = sourceSheet.Cells.MaxDataColumn;

            // If the source sheet is empty, nothing to sync.
            if (maxRow < 0 || maxColumn < 0)
            {
                Console.WriteLine("Source worksheet contains no data to synchronize.");
                return;
            }

            int changesCopied = 0;

            // Iterate through each cell in the used range.
            for (int row = 0; row <= maxRow; row++)
            {
                for (int col = 0; col <= maxColumn; col++)
                {
                    Cell sourceCell = sourceSheet.Cells[row, col];
                    Cell targetCell = targetSheet.Cells[row, col];

                    // Compare the underlying values.
                    // Use object.Equals to handle nulls and different types safely.
                    object sourceValue = sourceCell.Value;
                    object targetValue = targetCell.Value;

                    bool valuesDiffer = !ObjectEquals(sourceValue, targetValue);

                    // Additionally, if the source cell contains a formula, we consider it a change
                    // because the target may have an outdated formula or a static value.
                    bool sourceHasFormula = !string.IsNullOrEmpty(sourceCell.Formula);
                    bool targetHasFormula = !string.IsNullOrEmpty(targetCell.Formula);
                    bool formulaDiffers = sourceHasFormula != targetHasFormula ||
                                          (sourceHasFormula && targetHasFormula && sourceCell.Formula != targetCell.Formula);

                    if (valuesDiffer || formulaDiffers)
                    {
                        // Copy value or formula.
                        if (sourceHasFormula)
                        {
                            targetCell.Formula = sourceCell.Formula;
                        }
                        else
                        {
                            targetCell.PutValue(sourceValue);
                        }

                        // Copy style (font, color, number format, etc.).
                        Style sourceStyle = sourceCell.GetStyle();
                        targetCell.SetStyle(sourceStyle);

                        changesCopied++;
                    }
                }
            }

            // Save the updated target workbook.
            try
            {
                targetWorkbook.Save(outputPath);
                Console.WriteLine($"Synchronization complete. {changesCopied} cell(s) updated.");
                Console.WriteLine($"Saved synchronized workbook to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error saving synchronized workbook: {ex.Message}");
            }
        }

        private static bool ObjectEquals(object a, object b)
        {
            if (ReferenceEquals(a, b))
                return true;

            if (a is null || b is null)
                return false;

            // If both are IComparable, try to compare after converting to string.
            // This helps when one side is a double and the other is an int with the same value.
            if (a is IComparable && b is IComparable)
            {
                try
                {
                    double da = Convert.ToDouble(a);
                    double db = Convert.ToDouble(b);
                    return Math.Abs(da - db) < 1e-10;
                }
                catch
                {
                    // Fallback to default Equals if conversion fails.
                }
            }

            return a.Equals(b);
        }
    }
}
