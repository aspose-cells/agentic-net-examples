// Title: Create a line chart with a custom formatted date X‑axis (dd-MMM-yyyy) using Aspose.Cells for .NET (C#)
// Common Searches: how to format the X axis dates in an Aspose.Cells line chart C# | Aspose.Cells set custom date pattern for chart category axis .NET | C# create line chart with monthly dates and custom date format using Aspose.Cells | apply date style to chart axis in Aspose.Cells workbook | Aspose.Cells chart date axis formatting example
// Tags: line chart date axis formatting Aspose.Cells | custom date pattern category axis .NET | Aspose.Cells chart X axis date style | apply date format to chart axis C# | OoxmlSaveOptions create directory

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace AsposeCellsDateAxisDemo
{
    // The example creates a workbook, adds monthly dates with a custom dd-MMM-yyyy style, populates corresponding values, inserts a line chart, assigns the dates as the category (X) axis, sets axis titles, applies the custom date format to the X axis, and saves the file as an XLSX workbook using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path where the workbook will be saved
                string outputDir = Path.Combine(Environment.CurrentDirectory, "Output");
                string outputPath = Path.Combine(outputDir, "DateAxisChart.xlsx");

                // Ensure the output directory exists
                if (!Directory.Exists(outputDir))
                    Directory.CreateDirectory(outputDir);

                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Create a style for date formatting
                Style dateStyle = workbook.CreateStyle();
                dateStyle.Custom = "dd-MMM-yyyy";

                // Populate sample time‑series data (dates in column A, values in column B)
                DateTime startDate = new DateTime(2023, 1, 1);
                for (int i = 0; i < 12; i++)
                {
                    // Date values with custom date style
                    Cell dateCell = cells[i + 1, 0];
                    dateCell.PutValue(startDate.AddMonths(i));
                    dateCell.SetStyle(dateStyle);

                    // Corresponding numeric values (example series)
                    cells[i + 1, 1].PutValue(50 + i * 5);
                }

                // Add a line chart that will use the dates as the X (category) axis
                int chartIndex = sheet.Charts.Add(ChartType.Line, 15, 0, 30, 10);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data source for the series (values) and the category data (dates)
                chart.NSeries.Add("B2:B13", true);
                chart.NSeries.CategoryData = "A2:A13";

                // Configure axis titles
                chart.CategoryAxis.Title.Text = "Month";
                chart.ValueAxis.Title.Text = "Sales";

                // Set a title for the chart
                chart.Title.Text = "Monthly Sales (Date Axis)";

                // Save the workbook using OoxmlSaveOptions (supports CreateDirectory)
                OoxmlSaveOptions saveOptions = new OoxmlSaveOptions(SaveFormat.Xlsx)
                {
                    CreateDirectory = true
                };
                workbook.Save(outputPath, saveOptions);

                Console.WriteLine($"Workbook saved successfully to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
