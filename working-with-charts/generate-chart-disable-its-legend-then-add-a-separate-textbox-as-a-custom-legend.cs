// Title: Generate a column chart in Excel with Aspose.Cells for .NET, hide the default legend, and add a custom textbox legend
// Common Searches: Aspose.Cells C# hide chart legend and insert a textbox as custom legend | How to create a column chart without a built‑in legend using Aspose.Cells .NET | Add a custom legend textbox to an Excel chart with Aspose.Cells in C# | Replace Excel chart legend with a shape textbox using Aspose.Cells API | Aspose.Cells example for disabling chart legend and adding custom legend text
// Tags: disable chart legend Aspose.Cells | add textbox shape as custom legend Aspose.Cells | create column chart Excel Aspose.Cells C# | custom legend implementation Aspose.Cells .NET | format textbox legend Aspose.Cells chart

using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace CustomLegendExample
{
    // This C# example creates a new workbook, populates sample sales data, adds a column chart, disables the chart's built‑in legend, inserts a textbox shape containing custom legend text, applies basic formatting to the textbox, and saves the workbook as an XLSX file using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data for the chart
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["A2"].PutValue("Q1");
                sheet.Cells["A3"].PutValue("Q2");
                sheet.Cells["A4"].PutValue("Q3");

                sheet.Cells["B1"].PutValue("Sales");
                sheet.Cells["B2"].PutValue(12000);
                sheet.Cells["B3"].PutValue(15000);
                sheet.Cells["B4"].PutValue(18000);

                // Add a column chart to the worksheet
                int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 8);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data source for the chart
                chart.NSeries.Add("B2:B4", true);          // Values
                chart.NSeries.CategoryData = "A2:A4";      // Categories

                // Disable the built‑in legend
                chart.Legend.IsDeleted = true;

                // Add a separate textbox to act as a custom legend
                // Parameters: upperLeftRow, upperLeftColumn, lowerRightRow, lowerRightColumn, height, width
                Shape textBox = sheet.Shapes.AddTextBox(22, 0, 30, 5, 100, 200);

                // Set the text of the custom legend
                textBox.Text = "Sales Legend:\nQ1 – 12,000\nQ2 – 15,000\nQ3 – 18,000";

                // Optional: format the textbox appearance
                textBox.Font.IsBold = true;
                textBox.Font.Size = 10;

                // Set fill pattern (solid) and background color
                textBox.Fill.Pattern = FillPattern.Solid;
                // Uncomment if supported: textBox.Fill.ForeColor = Color.LightYellow;

                // Set line weight
                textBox.Line.Weight = 1;
                // Uncomment if supported: textBox.Line.ForeColor = Color.DarkGray;

                // Save the workbook to a file
                string outputPath = "CustomLegendChart.xlsx";

                // Ensure the directory exists before saving
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the chart with a custom legend:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
