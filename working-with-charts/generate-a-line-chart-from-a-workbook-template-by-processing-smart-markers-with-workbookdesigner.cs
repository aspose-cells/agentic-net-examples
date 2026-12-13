// Title: Create a line chart from an Excel template with Smart Markers using Aspose.Cells WorkbookDesigner in C#
// Common Searches: how to add a line chart to an Excel file after processing Smart Markers with Aspose.Cells C# | binding a DataTable to WorkbookDesigner and generating a line chart programmatically | Aspose.Cells example for creating a line chart from template range A1:B7 | setting chart title and axis titles in an Aspose.Cells line chart using C# | process Smart Markers then insert a line chart with WorkbookDesigner
// Tags: WorkbookDesigner bind DataTable Smart Markers | Aspose.Cells create line chart programmatically | set chart data range Aspose.Cells | add chart titles Aspose.Cells C# | process Smart Markers before chart Aspose.Cells

using System;
using System.Data;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace SmartMarkerLineChartDemo
{
    // This example loads an Excel template containing Smart Markers, binds a DataTable named 'Data' to the WorkbookDesigner, processes the markers to fill the worksheet, adds a line chart covering cells A1:B7, assigns chart, category, and value axis titles, and saves the result as a new XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            const string templatePath = "Template.xlsx";
            const string resultPath = "ResultWithLineChart.xlsx";

            try
            {
                // Verify that the template file exists to avoid FileNotFoundException.
                if (!File.Exists(templatePath))
                {
                    Console.Error.WriteLine($"Template file not found: '{templatePath}'.");
                    return;
                }

                // Load the workbook template that contains Smart Markers.
                var designer = new WorkbookDesigner
                {
                    Workbook = new Workbook(templatePath)
                };

                // Prepare a DataTable that matches the Smart Markers in the template.
                var dataTable = new DataTable("Data");
                dataTable.Columns.Add("Category", typeof(string));
                dataTable.Columns.Add("Value", typeof(double));

                dataTable.Rows.Add("Jan", 120.5);
                dataTable.Rows.Add("Feb", 135.0);
                dataTable.Rows.Add("Mar", 150.75);
                dataTable.Rows.Add("Apr", 160.25);
                dataTable.Rows.Add("May", 170.0);
                dataTable.Rows.Add("Jun", 180.5);

                // Bind the DataTable to the designer (name must match the marker prefix).
                designer.SetDataSource("Data", dataTable);

                // Process the Smart Markers to populate the worksheet with data.
                designer.Process();

                // After processing, add a line chart based on the populated data.
                Worksheet sheet = designer.Workbook.Worksheets[0];

                // Add a line chart positioned below the data (rows 10‑25, columns A‑H).
                int chartIndex = sheet.Charts.Add(ChartType.Line, 10, 0, 25, 7);
                Chart lineChart = sheet.Charts[chartIndex];

                // Define the data range for the chart (including headers).
                lineChart.SetChartDataRange("A1:B7", true);

                // Set chart and axis titles.
                lineChart.Title.Text = "Monthly Sales";

                lineChart.CategoryAxis.Title.Text = "Month";

                lineChart.ValueAxis.Title.Text = "Sales (Units)";

                // Save the resulting workbook.
                designer.Workbook.Save(resultPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook successfully saved to '{resultPath}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while generating the line chart:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
