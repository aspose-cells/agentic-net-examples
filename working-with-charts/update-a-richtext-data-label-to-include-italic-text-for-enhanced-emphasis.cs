using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace RichTextDataLabelDemo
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

                // Populate sample data for the chart
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Value");
                sheet.Cells["A2"].PutValue("Q1");
                sheet.Cells["B2"].PutValue(150);
                sheet.Cells["A3"].PutValue("Q2");
                sheet.Cells["B3"].PutValue(200);
                sheet.Cells["A4"].PutValue("Q3");
                sheet.Cells["B4"].PutValue(250);
                sheet.Cells["A5"].PutValue("Q4");
                sheet.Cells["B5"].PutValue(300);

                // Add a column chart
                int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 25, 15);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data source for the chart
                chart.NSeries.Add("B2:B5", true);
                chart.NSeries.CategoryData = "A2:A5";

                // Enable data labels for the first series
                DataLabels dataLabels = chart.NSeries[0].DataLabels;
                dataLabels.ShowValue = true;               // Show the numeric value
                dataLabels.IsTextWrapped = true;           // Allow wrapping if needed

                // Set the full text of the data label (optional, overrides default value)
                // Example: "Sales: 150"
                // We'll set a generic label and then italicize the numeric part.
                dataLabels.Text = "Sales: 150";

                // Determine the start index and length of the part to be italicized.
                // In the string "Sales: 150", the number starts at index 7 and has length 3.
                int italicStart = 7;
                int italicLength = 3;

                // Retrieve the FontSetting for the specified character range
                FontSetting fontSetting = dataLabels.Characters(italicStart, italicLength);
                if (fontSetting != null && fontSetting.Font != null)
                {
                    // Apply italic style
                    fontSetting.Font.IsItalic = true;

                    // Optionally change the color to make the emphasis clearer
                    fontSetting.Font.Color = Color.Blue;
                }
                else
                {
                    Console.WriteLine("Failed to obtain FontSetting for the specified range.");
                }

                // Save the workbook
                string outputPath = "RichTextDataLabelItalic.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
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