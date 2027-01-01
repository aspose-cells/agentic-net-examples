// Title: Format data labels of the second series in a column chart with bold red font and opaque background using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set bold red font for data labels of a specific chart series | How to apply opaque background mode to chart data labels with Aspose.Cells | Customize second series data label appearance in a column chart using Aspose.Cells .NET | Change data label style for a particular series in Aspose.Cells chart | Set data label font weight and color for a chart series in Aspose.Cells API
// Tags: second series data label formatting Aspose.Cells | bold red font chart labels C# | opaque background mode for chart data labels Aspose.Cells | column chart data label styling .NET | Aspose.Cells chart series label customization

using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace AsposeCellsDataLabelFormatting
{
    // The example creates a workbook, adds a column chart with two series, enables data labels, and then formats the second series' data labels by making the font bold, setting the text color to red, and applying an opaque background before saving the file as an XLSX document.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data for two series
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["A2"].PutValue("Jan");
                sheet.Cells["A3"].PutValue("Feb");
                sheet.Cells["A4"].PutValue("Mar");

                sheet.Cells["B1"].PutValue("Series 1");
                sheet.Cells["B2"].PutValue(10);
                sheet.Cells["B3"].PutValue(20);
                sheet.Cells["B4"].PutValue(30);

                sheet.Cells["C1"].PutValue("Series 2");
                sheet.Cells["C2"].PutValue(15);
                sheet.Cells["C3"].PutValue(25);
                sheet.Cells["C4"].PutValue(35);

                // Add a column chart to the worksheet
                int chartIndex = sheet.Charts.Add(ChartType.Column, 6, 0, 20, 10);
                Chart chart = sheet.Charts[chartIndex];

                // Add series and set category data
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries[0].Name = "Series 1";

                chart.NSeries.Add("C2:C4", true);
                chart.NSeries[1].Name = "Series 2";

                chart.NSeries.CategoryData = "A2:A4";

                // Enable data labels for both series
                chart.NSeries[0].DataLabels.ShowValue = true;
                chart.NSeries[1].DataLabels.ShowValue = true;

                // ------------------------------------------------------------
                // Format data labels of the SECOND series (index 1)
                // ------------------------------------------------------------
                DataLabels secondSeriesLabels = chart.NSeries[1].DataLabels;

                // Make the font bold and set text color to red
                secondSeriesLabels.Font.IsBold = true;
                secondSeriesLabels.Font.Color = Color.Red;

                // Set background mode to opaque (background color defaults to white)
                secondSeriesLabels.BackgroundMode = BackgroundMode.Opaque;

                // Save the workbook to a file
                string outputPath = "FormattedDataLabels.xlsx";

                // Ensure the directory exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved to '{outputPath}'.");
                Console.WriteLine("Data labels of the second series are formatted with bold, red text on an opaque background.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}
