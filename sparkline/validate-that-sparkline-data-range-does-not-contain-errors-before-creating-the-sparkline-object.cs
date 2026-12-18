// Title: Validate Excel sparkline source range for error cells with Aspose.Cells for .NET before creating the sparkline
// Common Searches: Aspose.Cells C# check for #DIV/0! error in sparkline source range | validate Excel sparkline data range for errors before adding sparkline using Aspose.Cells | skip sparkline creation in .NET when source cells contain formula errors | detect error cells in a worksheet range prior to sparkline generation with Aspose.Cells | prevent Aspose.Cells sparkline from using cells that evaluate to errors
// Tags: sparkline source range error validation Aspose.Cells | detect error cells in worksheet Aspose.Cells C# | conditional sparkline creation based on data integrity | line sparkline customization Aspose.Cells | Excel formula error handling Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using System.Drawing;

namespace SparklineValidationDemo
{
    // The example creates a workbook, inserts numeric values and an intentional #DIV/0! error, forces formula calculation, and then validates the specified data range (A1:D1) by iterating each cell and checking for CellValueType.IsError. If any error cell is found, the program logs the issue, saves the workbook without a sparkline, and exits. When the range is error‑free, it adds a line‑type sparkline group, customizes high/low points, and saves the workbook with the sparkline.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path where the output workbook will be saved
                string outputPath = "SparklineValidated.xlsx";

                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // ------------------------------------------------------------
                // 1. Populate sample data (including an intentional error)
                // ------------------------------------------------------------
                // Normal numeric data
                sheet.Cells["A1"].PutValue(5);
                sheet.Cells["B1"].PutValue(2);
                sheet.Cells["C1"].PutValue(1);
                sheet.Cells["D1"].PutValue(3);

                // Introduce an error value (#DIV/0!) in cell C1
                // The formula will evaluate to an error after calculation
                sheet.Cells["C1"].Formula = "=1/0";

                // Force formula calculation so that the error materialises
                workbook.CalculateFormula();

                // ------------------------------------------------------------
                // 2. Define the data range for the sparkline
                // ------------------------------------------------------------
                string dataRange = "A1:D1";

                // ------------------------------------------------------------
                // 3. Validate that the data range does NOT contain any error cells
                // ------------------------------------------------------------
                bool rangeIsValid = ValidateRangeForErrors(sheet, dataRange);

                if (!rangeIsValid)
                {
                    Console.WriteLine($"The data range \"{dataRange}\" contains error cells. Sparkline will NOT be created.");
                    // Save the workbook (without sparkline) and exit
                    workbook.Save(outputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Workbook saved to \"{outputPath}\".");
                    return;
                }

                // ------------------------------------------------------------
                // 4. Create the sparkline group and add a sparkline
                // ------------------------------------------------------------
                // Define where the sparkline will be placed (column F, row 1)
                CellArea sparklineLocation = new CellArea
                {
                    StartRow = 0,
                    EndRow = 0,
                    StartColumn = 5, // Column F (0‑based index)
                    EndColumn = 5
                };

                // Add a sparkline group (Line type) with the validated data range
                int groupIndex = sheet.SparklineGroups.Add(
                    SparklineType.Line,   // type of sparkline
                    dataRange,            // source data range
                    false,                // ignore hidden cells
                    sparklineLocation);   // where the sparkline cells will be placed

                SparklineGroup group = sheet.SparklineGroups[groupIndex];

                // Add a sparkline to the group (the same range is used for each sparkline)
                int sparklineIdx = group.Sparklines.Add(dataRange, sparklineLocation.StartRow, sparklineLocation.StartColumn);
                Sparkline sparkline = group.Sparklines[sparklineIdx];

                // Optional customisation
                sparkline.DataRange = dataRange;
                group.ShowHighPoint = true;
                group.ShowLowPoint = true;
                group.HighPointColor.Color = Color.Green;
                group.LowPointColor.Color = Color.Red;
                group.LineWeight = 1.0;

                // ------------------------------------------------------------
                // 5. Save the workbook
                // ------------------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Sparkline created successfully and workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An unexpected error occurred: {ex.Message}");
            }
        }

        /// <param name="sheet">Worksheet containing the range.</param>
        /// <param name="range">A string representation of the range (e.g., "A1:D5").</param>
        /// <returns>True if the range is error‑free; false otherwise.</returns>
        private static bool ValidateRangeForErrors(Worksheet sheet, string range)
        {
            try
            {
                // Split the range into start and end cell references
                string[] parts = range.Split(':');
                if (parts.Length != 2)
                {
                    Console.WriteLine($"Unable to parse range \"{range}\".");
                    return false;
                }

                // Create a CellArea from the start and end cells
                CellArea area = CellArea.CreateCellArea(parts[0], parts[1]);

                // Iterate through each cell in the area
                for (int row = area.StartRow; row <= area.EndRow; row++)
                {
                    for (int col = area.StartColumn; col <= area.EndColumn; col++)
                    {
                        Cell cell = sheet.Cells[row, col];

                        // CellValueType.IsError indicates an error such as #DIV/0!, #N/A, etc.
                        if (cell.Type == CellValueType.IsError)
                        {
                            Console.WriteLine($"Error found at {cell.Name} (value: {cell.StringValue}).");
                            return false;
                        }
                    }
                }

                // No errors detected
                return true;
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error while validating range \"{range}\": {ex.Message}");
                return false;
            }
        }
    }
}
