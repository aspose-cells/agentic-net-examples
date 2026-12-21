// Title: Generate a line sparkline on a summary sheet that pulls data from another worksheet (DataSheet) using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# create sparkline that references a different worksheet | how to set sparkline data range to another sheet in Aspose.Cells .NET | add line sparkline to summary worksheet from DataSheet range B2:B5 using Aspose.Cells | customize high and low points of a cross‑sheet sparkline in C# | save workbook with cross‑sheet sparkline using Aspose.Cells SaveFormat Xlsx
// Tags: cross-sheet sparkline data range Aspose.Cells | line sparkline group C# | sparkline high low point customization | summary worksheet sparkline placement | Aspose.Cells SaveFormat Xlsx workbook

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace CrossSheetSparklineDemo
{
    // The example creates a workbook, adds a 'DataSheet' worksheet with sample data, then adds a 'Summary' worksheet where a line sparkline is placed in cell F1. The sparkline references the range DataSheet!B2:B5, shows high and low points with custom colors, and the workbook is saved as CrossSheetSparkline.xlsx using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // -------------------------------------------------
                // 1. Create the source data worksheet named "DataSheet"
                // -------------------------------------------------
                Worksheet dataSheet = workbook.Worksheets[0];
                dataSheet.Name = "DataSheet";

                // Populate some sample data in DataSheet (A1:D5)
                // Row 1: Headers
                dataSheet.Cells["A1"].PutValue("Month");
                dataSheet.Cells["B1"].PutValue("Product A");
                dataSheet.Cells["C1"].PutValue("Product B");
                dataSheet.Cells["D1"].PutValue("Product C");

                // Rows 2-5: Sample numeric data
                string[] months = { "Jan", "Feb", "Mar", "Apr" };
                double[,] values = {
                    { 120, 150, 130 },
                    { 135, 160, 145 },
                    { 140, 170, 155 },
                    { 150, 180, 165 }
                };

                for (int i = 0; i < months.Length; i++)
                {
                    dataSheet.Cells[i + 1, 0].PutValue(months[i]); // Column A (Month)
                    dataSheet.Cells[i + 1, 1].PutValue(values[i, 0]); // Column B
                    dataSheet.Cells[i + 1, 2].PutValue(values[i, 1]); // Column C
                    dataSheet.Cells[i + 1, 3].PutValue(values[i, 2]); // Column D
                }

                // -------------------------------------------------
                // 2. Create a worksheet to host the sparkline(s)
                // -------------------------------------------------
                int summaryIndex = workbook.Worksheets.Add();
                Worksheet summarySheet = workbook.Worksheets[summaryIndex];
                summarySheet.Name = "Summary";

                // Add a label for the sparkline
                summarySheet.Cells["A1"].PutValue("Trend for Product A (DataSheet!B2:B5)");

                // -------------------------------------------------
                // 3. Add a sparkline group that references data on DataSheet
                // -------------------------------------------------
                // Define where the sparkline will be placed (cell F1)
                CellArea sparklineLocation = new CellArea
                {
                    StartRow = 0,   // Row 1 (zero‑based)
                    EndRow = 0,
                    StartColumn = 5, // Column F (zero‑based)
                    EndColumn = 5
                };

                // Data range on DataSheet (B2:B5) – note the sheet name prefix
                string dataRange = "DataSheet!B2:B5";

                // Add a line sparkline group
                int groupIdx = summarySheet.SparklineGroups.Add(
                    SparklineType.Line,   // Sparkline type
                    dataRange,            // Data range (cross‑sheet reference)
                    false,                // Plot empty cells as gaps
                    sparklineLocation     // Where the sparkline will appear
                );

                SparklineGroup sparklineGroup = summarySheet.SparklineGroups[groupIdx];

                // Optionally customize the sparkline appearance
                sparklineGroup.ShowHighPoint = true;
                sparklineGroup.ShowLowPoint = true;
                sparklineGroup.HighPointColor.Color = System.Drawing.Color.Green;
                sparklineGroup.LowPointColor.Color = System.Drawing.Color.Red;
                sparklineGroup.LineWeight = 1.0;

                // -------------------------------------------------
                // 4. Save the workbook
                // -------------------------------------------------
                string outputPath = "CrossSheetSparkline.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the sparkline:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
