// Title: Set default row height and auto‑fit only formula‑containing rows in an Excel workbook using Aspose.Cells for .NET
// Common Searches: how to set default row height and auto‑fit rows with formulas in Aspose.Cells C# | Aspose.Cells C# auto‑fit row height after calculating formulas only for rows that have formulas | C# code to apply Cells.StandardHeight then auto‑fit rows containing formulas in an XLSX file with Aspose.Cells | auto‑fit row height for formula rows using Aspose.Cells .NET after workbook.CalculateFormula | detect IsFormula cells and auto‑fit those rows in Aspose.Cells worksheet
// Tags: Cells.StandardHeight property Aspose.Cells | row auto‑fit based on formula detection | Workbook.CalculateFormula before row sizing | IsFormula cell check Aspose.Cells | worksheet iteration set default row height

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsStandardHeightAutoFit
{
    // The example loads an XLSX workbook with Aspose.Cells, sets each worksheet's default row height via Cells.StandardHeight, recalculates all formulas, scans each row for formula cells using the IsFormula flag, auto‑fits the height of rows that contain formulas with AutoFitRow, and saves the modified file.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: AsposeCellsStandardHeightAutoFit <input.xlsx> <output.xlsx>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook from the specified file
                Workbook workbook = new Workbook(inputPath);

                // Iterate through all worksheets in the workbook
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Set the default row height (StandardHeight) for the worksheet
                    // The value is in points; 15 is a typical default height
                    sheet.Cells.StandardHeight = 15.0;

                    // Ensure all formulas are calculated before auto‑fitting
                    // (optional but guarantees that formula results are up‑to‑date)
                    workbook.CalculateFormula();

                    // Determine the range that actually contains data
                    int maxRow = sheet.Cells.MaxDataRow;
                    int maxCol = sheet.Cells.MaxDataColumn;

                    // Loop through each row that has data
                    for (int row = 0; row <= maxRow; row++)
                    {
                        bool rowHasFormula = false;

                        // Scan the cells in the current row for a formula
                        for (int col = 0; col <= maxCol; col++)
                        {
                            Cell cell = sheet.Cells[row, col];
                            if (cell != null && cell.IsFormula)
                            {
                                rowHasFormula = true;
                                break; // No need to check remaining cells in this row
                            }
                        }

                        // If the row contains at least one formula, auto‑fit its height
                        if (rowHasFormula)
                        {
                            sheet.AutoFitRow(row);
                        }
                    }
                }

                // Save the modified workbook to the output path
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook processed successfully. Saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
