using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace SparklineNamedRangeExample
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data (A1:D10)
                for (int row = 0; row < 10; row++)
                {
                    for (int col = 0; col < 4; col++)
                    {
                        // Simple data: (row+1) * (col+1)
                        sheet.Cells[row, col].PutValue((row + 1) * (col + 1));
                    }
                }

                // Define a named range "SalesData" that refers to A1:D10 at the workbook level
                // First add the name, then set its reference
                int nameIndex = workbook.Worksheets.Names.Add("SalesData");
                Name salesDataName = workbook.Worksheets.Names[nameIndex];
                salesDataName.RefersTo = "=$A$1:$D$10";

                // Define the cell area where the sparkline will be placed (L8)
                // Column L -> index 11 (0‑based), Row 8 -> index 7 (0‑based)
                CellArea sparkArea = new CellArea
                {
                    StartRow = 7,
                    EndRow = 7,
                    StartColumn = 11,
                    EndColumn = 11
                };

                // Add a sparkline group using the named range as the data source
                // SparklineType.Line is used; set isVertical = false (data is in rows)
                int groupIdx = sheet.SparklineGroups.Add(SparklineType.Line, "SalesData", false, sparkArea);
                SparklineGroup group = sheet.SparklineGroups[groupIdx];

                // Optional: customize the sparkline appearance
                group.ShowHighPoint = true;
                group.ShowLowPoint = true;
                group.HighPointColor.Color = Color.Green;
                group.LowPointColor.Color = Color.Red;
                group.LineWeight = 1.0;

                // Save the workbook
                string outputPath = "Sparkline_With_NamedRange.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}