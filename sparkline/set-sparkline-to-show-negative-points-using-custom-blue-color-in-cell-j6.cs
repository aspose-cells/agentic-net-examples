// Title: Set a custom blue color for negative points in a line sparkline located in cell J6 using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells example to change the color of negative values in a sparkline | how to apply a blue color to negative points of a line sparkline in Excel with Aspose.Cells | Aspose.Cells set negative point color for sparkline placed in J6 | customizing sparkline negative markers color using Aspose.Cells .NET | line sparkline negative values styling code sample Aspose.Cells C#
// Tags: sparkline negative points color Aspose.Cells | line sparkline custom color .NET | apply blue color to sparkline negative values | sparkline group negative points styling | cell J6 sparkline customization Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace SparklineNegativePointsColorDemo
{
    // The C# program creates a workbook, fills A1:A10 with mixed numbers, adds a line sparkline to cell J6, sets a custom blue CellsColor for the sparkline's NegativePointsColor property, and saves the file as SparklineNegativePointsColor.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data with positive and negative values in column A (A1:A10)
                double[] sampleData = { 5, -3, 8, -2, 7, -6, 4, -1, 9, -4 };
                for (int i = 0; i < sampleData.Length; i++)
                {
                    sheet.Cells[i, 0].PutValue(sampleData[i]); // Column 0 = "A"
                }

                // Define the data range and the location where the sparkline will appear (cell J6)
                string dataRange = "A1:A10";
                CellArea location = CellArea.CreateCellArea("J6", "J6");

                // Add a line sparkline group (type code 0) to the worksheet
                int groupIndex = sheet.SparklineGroups.Add(0, dataRange, false, location);
                SparklineGroup sparklineGroup = sheet.SparklineGroups[groupIndex];

                // Create a CellsColor for the negative points (custom blue)
                CellsColor negativeColor = workbook.CreateCellsColor();
                negativeColor.Color = Color.Blue;
                sparklineGroup.NegativePointsColor = negativeColor;

                // Optionally enable markers to make negative points more visible
                // sparklineGroup.ShowMarkers = true;

                // Save the workbook
                string outputPath = "SparklineNegativePointsColor.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Sparkline in cell J6 now displays negative points in custom blue color.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
