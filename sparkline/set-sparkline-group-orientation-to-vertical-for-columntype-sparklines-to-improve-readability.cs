// Title: How to set vertical orientation for column sparklines using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set column sparkline orientation to vertical | C# Aspose.Cells SparklineGroup PlotRightToLeft false example | Create vertical column sparklines in an Excel workbook using Aspose.Cells | Aspose.Cells .NET change sparkline direction for column type | How to display column sparklines vertically with Aspose.Cells API
// Tags: Aspose.Cells SparklineGroup PlotRightToLeft property | vertical column sparkline orientation Aspose.Cells | C# Aspose.Cells column sparkline configuration | Aspose.Cells create column sparklines .xlsx | Aspose.Cells sparkline high low point styling

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace SparklineOrientationDemo
{
    // The example creates a new workbook, fills a 4x5 data range, adds a column‑type SparklineGroup covering rows A1:E4, and places the sparklines in column G. Setting the SparklineGroup's PlotRightToLeft property to false renders the column sparklines vertically. High and low points are highlighted with custom colors, and the workbook is saved as SparklineVerticalColumn.xlsx.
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

                // Populate sample data for the sparkline (4 rows, 5 columns)
                // Data will be placed in columns A to E (0‑4) and rows 1 to 4 (0‑3)
                for (int row = 0; row < 4; row++)
                {
                    for (int col = 0; col < 5; col++)
                    {
                        // Simple arithmetic data to make the sparkline visible
                        sheet.Cells[row, col].PutValue((row + 1) * (col + 1));
                    }
                }

                // Define the destination area where the sparklines will be placed.
                // We'll put one sparkline per row in column G (index 6).
                CellArea destination = new CellArea
                {
                    StartRow = 0,
                    EndRow = 3,
                    StartColumn = 6,
                    EndColumn = 6
                };

                // Add a sparkline group of type Column.
                // The data range for each sparkline is the row A‑E (A1:E1, A2:E2, …).
                // The third argument (false) means the data is plotted left‑to‑right.
                int groupIndex = sheet.SparklineGroups.Add(
                    SparklineType.Column,          // Column‑type sparkline
                    "A1:E4",                       // Source data range (4 rows)
                    false,                         // Plot left‑to‑right (horizontal direction)
                    destination);                  // Where the sparklines will appear

                // Retrieve the created group
                SparklineGroup columnGroup = sheet.SparklineGroups[groupIndex];

                // Explicitly set the orientation to vertical.
                // For column sparklines, vertical orientation is achieved by disabling
                // the right‑to‑left plotting flag.
                columnGroup.PlotRightToLeft = false;

                // Optional: improve readability by showing high/low points
                columnGroup.ShowHighPoint = true;
                columnGroup.ShowLowPoint = true;
                columnGroup.HighPointColor.Color = System.Drawing.Color.Green;
                columnGroup.LowPointColor.Color = System.Drawing.Color.Red;

                // Save the workbook
                string outputPath = "SparklineVerticalColumn.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the sparkline workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
