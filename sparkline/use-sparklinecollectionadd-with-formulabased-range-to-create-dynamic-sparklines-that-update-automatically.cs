// Title: Create a dynamic line sparkline in Aspose.Cells for .NET using a formula‑based named range
// Common Searches: how to create a sparkline that expands with an OFFSET named range in Aspose.Cells C# | Aspose.Cells C# add line sparkline with formula‑driven data source | dynamic sparkline that updates automatically when cell range changes in .NET | using SparklineGroup.Add with a named range to generate live sparklines in Excel via Aspose | C# example of recalculating formulas to refresh sparkline after adding rows
// Tags: add line sparkline with formula range Aspose.Cells | dynamic sparkline using OFFSET named range | sparkline group data source named range C# | auto‑updating sparkline after row insertion Aspose | customize sparkline high low point colors Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace SparklineDynamicDemo
{
    // The sample creates a workbook, defines a named range "DataRange" using an OFFSET formula that reads its height from cell E1, adds a line sparkline group at cell F1 referencing that named range, customizes high/low point colors, saves the file, then adds a new data row, updates E1, recalculates formulas, and saves a second file showing the sparkline automatically expanding to include the new row.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Populate initial data (5 rows, 4 columns)
                for (int row = 0; row < 5; row++)
                {
                    for (int col = 0; col < 4; col++)
                    {
                        cells[row, col].PutValue((row + 1) * (col + 1));
                    }
                }

                // Cell E1 will hold the number of rows to include in the dynamic range
                cells["E1"].PutValue(5);

                // Define a named range "DataRange" that expands based on the value in E1
                // OFFSET(start, rows, cols, height, width)
                // Start at A1, height = value in E1, width = 4 columns (A:D)
                string formula = "=OFFSET(Sheet1!$A$1,0,0,$E$1,4)";

                // Add the name and set its reference formula
                int nameIndex = workbook.Worksheets.Names.Add("DataRange");
                Name dataRangeName = workbook.Worksheets.Names[nameIndex];
                dataRangeName.RefersTo = formula;

                // Define the location where the sparkline will be placed (cell F1)
                CellArea sparklineLocation = new CellArea
                {
                    StartRow = 0,
                    EndRow = 0,
                    StartColumn = 5,
                    EndColumn = 5
                };

                // Add a sparkline group of type Line, using the named range as the data source
                int groupIndex = sheet.SparklineGroups.Add(SparklineType.Line, "DataRange", false, sparklineLocation);
                SparklineGroup sparklineGroup = sheet.SparklineGroups[groupIndex];

                // Add a sparkline to the group at F1 referencing the named range
                sparklineGroup.Sparklines.Add("DataRange", 0, 5);

                // Optional: customize appearance
                sparklineGroup.ShowHighPoint = true;
                sparklineGroup.ShowLowPoint = true;
                sparklineGroup.HighPointColor.Color = Color.Green;
                sparklineGroup.LowPointColor.Color = Color.Red;
                sparklineGroup.SeriesColor.Color = Color.Blue;
                sparklineGroup.LineWeight = 1.0;

                // Save the initial workbook
                string initialFile = "DynamicSparkline.xlsx";
                workbook.Save(initialFile);
                Console.WriteLine($"Initial workbook saved as '{initialFile}'. Sparkline reflects rows 1-5.");

                // ------------------------------
                // Update data to demonstrate dynamic behavior
                // Add a new row of data (row 6) and increase the row count in E1
                for (int col = 0; col < 4; col++)
                {
                    cells[5, col].PutValue(6 * (col + 1)); // Row index 5 = 6th row
                }
                cells["E1"].PutValue(6); // Expand the named range to include the new row

                // Recalculate formulas (required for the OFFSET named range to refresh)
                workbook.CalculateFormula();

                // Save the updated workbook
                string updatedFile = "DynamicSparklineUpdated.xlsx";
                workbook.Save(updatedFile);
                Console.WriteLine($"Updated workbook saved as '{updatedFile}'. Sparkline now reflects rows 1-6.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
