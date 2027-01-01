// Title: Create a backup worksheet in C# by enumerating cells and copying values, formulas, and styles with Aspose.Cells
// Common Searches: c# aspose.cells copy worksheet to new sheet preserving formulas | how to backup an Excel worksheet using Aspose.Cells .NET | enumerate used range cells Aspose.Cells C# example | duplicate worksheet with formatting and formulas Aspose.Cells | save workbook with additional backup sheet Aspose.Cells
// Tags: copy worksheet data Aspose.Cells | enumerate used range Aspose.Cells | preserve cell formulas Aspose.Cells | preserve cell styles Aspose.Cells | add backup worksheet .NET | save workbook as xlsx Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace WorksheetBackupDemo
{
    // The sample loads an existing workbook (or creates one with sample data), adds a "Backup" worksheet, iterates over the source sheet's used range, and copies each non‑empty cell's formula (or raw value) and style to the backup sheet before saving the file as an XLSX workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output file paths
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            // Load an existing workbook if it exists; otherwise create a new one with sample data
            Workbook workbook;
            if (File.Exists(inputPath))
            {
                try
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to load \"{inputPath}\": {ex.Message}");
                    return;
                }
            }
            else
            {
                workbook = new Workbook();
                Worksheet sampleSheet = workbook.Worksheets[0];
                sampleSheet.Name = "Source";

                // Populate some sample data
                sampleSheet.Cells["A1"].PutValue("Product");
                sampleSheet.Cells["B1"].PutValue("Price");
                sampleSheet.Cells["A2"].PutValue("Apple");
                sampleSheet.Cells["B2"].PutValue(1.25);
                sampleSheet.Cells["A3"].PutValue("Orange");
                sampleSheet.Cells["B3"].PutValue(0.95);
                sampleSheet.Cells["B4"].Formula = "=SUM(B2:B3)";
                workbook.CalculateFormula();

                Console.WriteLine("Created a new workbook with sample data because input file was not found.");
            }

            // Get the source worksheet (first worksheet)
            Worksheet sourceSheet = workbook.Worksheets[0];
            Cells sourceCells = sourceSheet.Cells;

            // Add a new worksheet for the backup
            int backupIndex = workbook.Worksheets.Add();
            Worksheet backupSheet = workbook.Worksheets[backupIndex];
            backupSheet.Name = "Backup";
            Cells backupCells = backupSheet.Cells;

            // Determine the used range
            int maxRow = sourceCells.MaxDataRow;
            int maxCol = sourceCells.MaxDataColumn;

            // Enumerate all cells in the used range and copy values/formulas
            for (int row = 0; row <= maxRow; row++)
            {
                for (int col = 0; col <= maxCol; col++)
                {
                    Cell srcCell = sourceCells[row, col];
                    // Skip empty cells
                    if (srcCell.Type == CellValueType.IsNull)
                        continue;

                    Cell destCell = backupCells[row, col];

                    if (!string.IsNullOrEmpty(srcCell.Formula))
                    {
                        // Copy formula (the formula string, not the calculated value)
                        destCell.Formula = srcCell.Formula;
                    }
                    else
                    {
                        // Copy the raw value (preserves data type)
                        destCell.PutValue(srcCell.Value);
                    }

                    // Copy style if needed (optional)
                    destCell.SetStyle(srcCell.GetStyle());
                }
            }

            // Save the workbook with the backup sheet
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
            finally
            {
                // Dispose the workbook to release resources
                workbook.Dispose();
            }
        }
    }
}
