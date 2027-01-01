// Title: How to populate an Excel chart data range with Aspose.Cells smart markers for automatic updates in C#
// Common Searches: Aspose.Cells C# example linking smart markers to a column chart data range | populate chart series from a DataTable using WorkbookDesigner smart markers | auto‑update Excel chart after smart marker row expansion in .NET | set NSeries range dynamically after processing smart markers with Aspose.Cells | create a column chart that reflects merged data rows via smart markers in C#
// Tags: smart markers chart data binding Aspose.Cells | WorkbookDesigner dynamic NSeries range C# | populate Excel chart from DataTable Aspose.Cells | auto updating column chart using smart markers | set chart category data after smart marker expansion | Aspose.Cells NSeries.Add with smart marker data

using System;
using System.Data;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace SmartMarkerChartDemo
{
    // The example creates a workbook, inserts smart markers for a DataTable, processes them with WorkbookDesigner to expand rows, calculates the resulting data range, assigns that range to a column chart's NSeries and category data, recalculates formulas, and saves the workbook as SmartMarkerChart.xlsx.
    class Program
    {
        static void Main()
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Set up headers
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Value");

                // Insert smart markers for data rows (starting at row 2)
                sheet.Cells["A2"].PutValue("&=Table.Category");
                sheet.Cells["B2"].PutValue("&=Table.Value");

                // Add a placeholder chart (no data range yet)
                int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 5);
                Chart chart = sheet.Charts[chartIndex];

                // Prepare the data source (a DataTable named "Table")
                DataTable dt = new DataTable("Table");
                dt.Columns.Add("Category", typeof(string));
                dt.Columns.Add("Value", typeof(double));
                dt.Rows.Add("Apple", 30);
                dt.Rows.Add("Banana", 45);
                dt.Rows.Add("Cherry", 25);
                dt.Rows.Add("Date", 40);

                // Configure WorkbookDesigner with the workbook and data source
                WorkbookDesigner designer = new WorkbookDesigner();
                designer.Workbook = workbook;
                designer.SetDataSource(dt);

                // Process smart markers – expands the row for each DataTable row
                designer.Process(true);

                // Compute the data range after processing
                int dataRowCount = dt.Rows.Count; // Number of data rows
                string dataRange = $"A2:B{1 + dataRowCount}";

                // Set chart data range using NSeries (preferred method)
                chart.NSeries.Add(dataRange, true);
                chart.NSeries.CategoryData = $"A2:A{1 + dataRowCount}";

                // Recalculate any formulas (optional)
                workbook.CalculateFormula();

                // Save the final workbook
                string outputPath = "SmartMarkerChart.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}
