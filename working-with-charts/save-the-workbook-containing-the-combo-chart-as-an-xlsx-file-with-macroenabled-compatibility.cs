// Title: Create a column‑line combo chart and save the workbook as a macro‑enabled XLSM file with Aspose.Cells for .NET
// Common Searches: how to add a column and line combo chart using Aspose.Cells in C# | saving an Aspose.Cells workbook with macros enabled programmatically | Aspose.Cells example to export a chart workbook to .xlsm format | C# code for generating sales and profit combo chart with Aspose.Cells | exporting a workbook containing a combo chart as a macro‑enabled file
// Tags: combo chart creation Aspose.Cells C# | macro-enabled workbook saving Aspose.Cells | column line series chart Aspose.Cells | export chart workbook to xlsm using Aspose.Cells | Aspose.Cells chart API example C#

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;   // Required for Chart and ChartType

namespace ComboChartMacroEnabled
{
    // The sample creates a new workbook, fills cells A1:C5 with sales and profit data, adds a column‑line combo chart, configures series and category labels, and saves the result as a macro‑enabled XLSM file using the SaveFormat.Xlsm option.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Get the first worksheet and name it
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Data";

                // Populate sample data for the combo chart
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["A2"].PutValue("Jan");
                sheet.Cells["A3"].PutValue("Feb");
                sheet.Cells["A4"].PutValue("Mar");
                sheet.Cells["A5"].PutValue("Apr");

                sheet.Cells["B1"].PutValue("Sales");
                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["B3"].PutValue(150);
                sheet.Cells["B4"].PutValue(170);
                sheet.Cells["B5"].PutValue(200);

                sheet.Cells["C1"].PutValue("Profit");
                sheet.Cells["C2"].PutValue(30);
                sheet.Cells["C3"].PutValue(45);
                sheet.Cells["C4"].PutValue(55);
                sheet.Cells["C5"].PutValue(70);

                // Add a combo chart (Column + Line)
                int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 25, 7);
                Chart chart = sheet.Charts[chartIndex];
                chart.Title.Text = "Sales and Profit";

                // First series (column)
                chart.NSeries.Add("B2:B5", true);
                chart.NSeries[0].Name = "Sales";

                // Second series (line)
                chart.NSeries.Add("C2:C5", true);
                chart.NSeries[1].Name = "Profit";
                chart.NSeries[1].Type = ChartType.Line;

                // Set category axis labels
                chart.NSeries.CategoryData = "A2:A5";

                // Save as macro‑enabled workbook
                string outputPath = "ComboChart.xlsm";
                workbook.Save(outputPath, SaveFormat.Xlsm);

                Console.WriteLine($"Workbook with combo chart saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating or saving the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
