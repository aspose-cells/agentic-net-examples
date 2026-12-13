// Title: Set a light gray solid fill for chart data label background using Aspose.Cells in C#
// Common Searches: how to change data label background color in an Aspose.Cells chart with C# | Aspose.Cells apply solid fill to data labels in a column chart | C# example for setting light gray fill on chart data labels using Aspose.Cells | customize data label area fill pattern in Aspose.Cells .NET | Aspose.Cells chart data label styling with solid background color
// Tags: Aspose.Cells chart data label background fill | C# solid fill pattern for chart data labels | light gray data label area fill Aspose.Cells | column chart data label styling .NET | set data label area color Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing; // Required for FillPattern and SolidFill

namespace DataLabelsBackgroundDemo
{
    // Demonstrates creating a workbook, adding a column chart, enabling data labels, and applying a solid light gray fill to the data label background while adjusting font properties, then saving the file as XLSX.
    class Program
    {
        static void Main(string[] args)
        {
            const string outputPath = "DataLabelsBackgroundDemo.xlsx";

            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 2. Populate sample data for the chart
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["A2"].PutValue("A");
                sheet.Cells["A3"].PutValue("B");
                sheet.Cells["A4"].PutValue("C");

                sheet.Cells["B1"].PutValue("Value");
                sheet.Cells["B2"].PutValue(15);
                sheet.Cells["B3"].PutValue(30);
                sheet.Cells["B4"].PutValue(45);

                // 3. Add a column chart to the worksheet
                int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 10);
                Chart chart = sheet.Charts[chartIndex];

                // 4. Set the data source for the chart
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";

                // 5. Access the DataLabels of the first series
                DataLabels dataLabels = chart.NSeries[0].DataLabels;

                // 6. Enable the display of values
                dataLabels.ShowValue = true;

                // 7. Apply a light gray background fill to the data labels
                dataLabels.Area.FillFormat.Pattern = FillPattern.Solid;
                dataLabels.Area.FillFormat.SolidFill.Color = Color.LightGray;

                // 8. Adjust text appearance for better contrast
                dataLabels.Font.Color = Color.Black;
                dataLabels.Font.Size = 10;
                dataLabels.Font.IsBold = false;

                // 9. Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
