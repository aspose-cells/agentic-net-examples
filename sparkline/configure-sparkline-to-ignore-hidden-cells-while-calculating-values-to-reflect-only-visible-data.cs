// Title: How to create a line sparkline in Aspose.Cells for C# that ignores hidden rows and columns
// Common Searches: Aspose.Cells C# sparkline ignore hidden rows and columns | Set DisplayHidden false for sparkline group in Aspose.Cells | Create line sparkline that skips hidden cells using Aspose.Cells API | Configure Excel sparkline to exclude hidden rows with Aspose.Cells C# | Aspose.Cells example for sparkline calculation without hidden rows
// Tags: Aspose.Cells line sparkline ignore hidden cells | DisplayHidden property sparkline group C# | Add sparkline from range A1:D10 Aspose.Cells | Hide rows columns Excel sparkline calculation Aspose | Sparkline high low point styling Aspose.Cells | Save workbook as XLSX with sparkline Aspose.Cells

using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

// The C# example creates a workbook, fills a 10‑row by 4‑column range, hides specific rows and a column, adds a line sparkline group covering A1:D10 placed in column E, sets DisplayHidden to false so hidden cells are excluded from sparkline calculations, applies high/low point styling, and saves the file as SparklineIgnoreHidden.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "Data";

            // Populate sample data (10 rows, 4 columns)
            for (int row = 0; row < 10; row++)
            {
                sheet.Cells[row, 0].PutValue(row + 1);          // A column
                sheet.Cells[row, 1].PutValue((row + 1) * 2);    // B column
                sheet.Cells[row, 2].PutValue((row + 1) * 3);    // C column
                sheet.Cells[row, 3].PutValue((row + 1) * 4);    // D column
            }

            // Hide some rows and a column to demonstrate the effect
            // Use the IsHidden property of Row and Column objects
            if (sheet.Cells.Rows.Count > 5 && sheet.Cells.Columns.Count > 2)
            {
                sheet.Cells.Rows[2].IsHidden = true;   // Hide row 3 (index 2)
                sheet.Cells.Rows[5].IsHidden = true;   // Hide row 6 (index 5)
                sheet.Cells.Columns[1].IsHidden = true; // Hide column B (index 1)
            }

            // Define the area where the sparkline will be placed (column E, rows 1‑10)
            CellArea sparkArea = new CellArea
            {
                StartRow = 0,
                EndRow = 9,
                StartColumn = 4,
                EndColumn = 4
            };

            // Add a line sparkline group that uses the range A1:D10 as source data
            int groupIndex = sheet.SparklineGroups.Add(SparklineType.Line, "A1:D10", false, sparkArea);
            SparklineGroup sparkGroup = sheet.SparklineGroups[groupIndex];

            // Configure the group to ignore hidden rows/columns while calculating values
            sparkGroup.DisplayHidden = false; // Hidden cells are NOT considered in calculations

            // Optional visual customizations
            sparkGroup.ShowHighPoint = true;
            sparkGroup.ShowLowPoint = true;
            sparkGroup.HighPointColor.Color = Color.Green;
            sparkGroup.LowPointColor.Color = Color.Red;
            sparkGroup.LineWeight = 1.0;

            // Save the workbook
            string outputPath = "SparklineIgnoreHidden.xlsx";

            // Ensure the output directory exists
            string directory = Path.GetDirectoryName(Path.GetFullPath(outputPath));
            if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
            {
                Directory.CreateDirectory(directory);
            }

            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
