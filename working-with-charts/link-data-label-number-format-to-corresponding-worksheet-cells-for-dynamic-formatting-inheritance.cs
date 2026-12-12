// Title: C# example: dynamically link chart data label number format to a worksheet cell using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set chart data label number format from a cell | Update Excel chart label format dynamically without recreating the chart in .NET | Link custom number format in a worksheet cell to chart data labels using Aspose.Cells | How to inherit number format changes from a source cell for Excel chart labels in C# | Aspose.Cells chart data labels custom format based on cell style
// Tags: Aspose.Cells chart data label number format linking | dynamic chart label formatting from worksheet cell | C# Aspose.Cells custom number format for chart labels | Excel chart data labels inheritance using cell style | Aspose.Cells column chart with linked number format

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace AsposeCellsDynamicDataLabelNumberFormat
{
    // The sample creates a workbook, populates sample data, defines a custom number format in cell D1, adds a column chart with data labels, assigns the data label NumberFormat property to the format retrieved from D1, saves the file, then changes the format in D1 to a percentage, reapplies the updated format to the chart's data labels, and saves again, demonstrating how to link and dynamically inherit number formats for chart data labels without recreating the chart.
    class Program
    {
        static void Main(string[] args)
        {
            const string outputPath = "DynamicDataLabelNumberFormat.xlsx";

            try
            {
                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 2. Populate sample data for the chart
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Value");
                sheet.Cells["A2"].PutValue("Jan");
                sheet.Cells["A3"].PutValue("Feb");
                sheet.Cells["A4"].PutValue("Mar");
                sheet.Cells["A5"].PutValue("Apr");
                sheet.Cells["B2"].PutValue(1234.56);
                sheet.Cells["B3"].PutValue(2345.67);
                sheet.Cells["B4"].PutValue(3456.78);
                sheet.Cells["B5"].PutValue(4567.89);

                // 3. Define a cell that holds the desired number format (source cell)
                const string formatSourceCellName = "D1";
                sheet.Cells[formatSourceCellName].PutValue(0); // value is irrelevant
                Style formatSourceStyle = workbook.CreateStyle();
                // Example custom format: currency with two decimals
                formatSourceStyle.Custom = "\"$\"#,##0.00;[Red]\"$\"-#,##0.00";
                sheet.Cells[formatSourceCellName].SetStyle(formatSourceStyle);

                // 4. Create a column chart using the data
                int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 25, 10);
                Chart chart = sheet.Charts[chartIndex];
                chart.Title.Text = "Monthly Sales";

                // Set the data range for the series (values) and categories
                chart.NSeries.Add("B2:B5", true);
                chart.NSeries.CategoryData = "A2:A5";

                // 5. Enable data labels to show the value of each point
                Series series = chart.NSeries[0];
                series.DataLabels.ShowValue = true; // corrected property

                // 6. Link the data label number format to the format source cell
                string linkedNumberFormat = sheet.Cells[formatSourceCellName].GetStyle().Custom;
                if (string.IsNullOrEmpty(linkedNumberFormat))
                {
                    linkedNumberFormat = "0.00"; // fallback format
                }
                series.DataLabels.NumberFormat = linkedNumberFormat;

                // 7. Save the workbook (first version)
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to '{outputPath}'. Data labels use format: {linkedNumberFormat}");

                // -----------------------------------------------------------------
                // Demonstrate dynamic inheritance: change the format in the source cell
                // and reapply it to the chart's data labels without recreating the chart.
                // -----------------------------------------------------------------
                formatSourceStyle.Custom = "0.00%";
                sheet.Cells[formatSourceCellName].SetStyle(formatSourceStyle);

                // Retrieve the new format string and reapply
                string updatedNumberFormat = sheet.Cells[formatSourceCellName].GetStyle().Custom;
                series.DataLabels.NumberFormat = updatedNumberFormat;

                // Save the workbook again (overwrites the previous file)
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook updated. Data labels now use format: {updatedNumberFormat}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
