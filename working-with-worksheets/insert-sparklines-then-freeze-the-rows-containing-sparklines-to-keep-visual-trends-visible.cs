using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using System.Drawing;

namespace SparklinesFreezeDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data (10 rows, 4 columns)
                for (int row = 0; row < 10; row++)
                {
                    for (int col = 0; col < 4; col++)
                    {
                        // Simple data: (row+1) * (col+1)
                        sheet.Cells[row, col].PutValue((row + 1) * (col + 1));
                    }
                }

                // Define the area where sparklines will be placed (column F, rows 1‑10)
                // Zero‑based indexes: column 5 (F), rows 0‑9
                CellArea sparklineArea = new CellArea
                {
                    StartRow = 0,
                    EndRow = 9,
                    StartColumn = 5,
                    EndColumn = 5
                };

                // Add a line sparkline group that uses the data range A1:D10
                int groupIndex = sheet.SparklineGroups.Add(
                    SparklineType.Line,   // Type of sparkline
                    "A1:D10",             // Data range
                    false,                // Plot right‑to‑left = false
                    sparklineArea);       // Destination cells for sparklines

                // Retrieve the created group to customize it (optional)
                SparklineGroup group = sheet.SparklineGroups[groupIndex];

                // Example customizations
                group.ShowHighPoint = true;
                group.ShowLowPoint = true;
                group.HighPointColor.Color = Color.Green;
                group.LowPointColor.Color = Color.Red;
                group.LineWeight = 1.0;

                // Freeze the rows that contain the sparklines.
                // Freeze first 10 rows (rows 0‑9). Use the 4‑parameter overload.
                sheet.FreezePanes(10, 0, 10, 0); // Freeze rows 1‑10, no columns frozen

                // Save the workbook
                string outputPath = "SparklinesWithFreeze.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Rows containing sparklines are frozen.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}