// Title: Create an Excel column chart with smart markers from a DataTable and set a dynamic title using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# populate column chart series using smart markers from a DataTable | bind DataTable values to Excel chart categories with smart markers in Aspose.Cells | set Excel chart title dynamically after WorkbookDesigner processes smart markers | calculate total sales and include it in chart title using Aspose.Cells .NET | use WorkbookDesigner to expand smart markers and update chart data in C#
// Tags: smart markers chart series binding Aspose.Cells | dynamic chart title generation Aspose.Cells | populate column chart from DataTable C# | WorkbookDesigner smart marker processing | total sales calculation for chart title | Excel column chart with smart markers

using System;
using System.Data;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace SmartMarkerChartDemo
{
    // The example creates a DataTable with quarterly sales, inserts smart markers into a worksheet, adds a column chart, binds the chart's series and categories to the smart markers using '&Data.Value' and '&Data.Category', sets an initial title placeholder, processes the workbook with WorkbookDesigner, computes the total sales, updates the chart title with the total, recalculates formulas, and saves the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------
                // 1. Prepare the data source
                // -----------------------------
                DataTable dt = new DataTable("Data");
                dt.Columns.Add("Category", typeof(string));
                dt.Columns.Add("Value", typeof(double));

                dt.Rows.Add("Q1", 12000);
                dt.Rows.Add("Q2", 15000);
                dt.Rows.Add("Q3", 18000);
                dt.Rows.Add("Q4", 21000);

                // -----------------------------
                // 2. Create a workbook and insert smart markers
                // -----------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Report";

                // Header row
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Value");

                // Smart marker rows – they will be expanded for each DataTable row
                sheet.Cells["A2"].PutValue("&Data.Category");
                sheet.Cells["B2"].PutValue("&Data.Value");

                // -----------------------------
                // 3. Add a chart and bind it to smart markers
                // -----------------------------
                int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 5);
                Chart chart = sheet.Charts[chartIndex];

                // Use smart markers for series data and categories
                // The '&' prefix tells Aspose.Cells to replace it with the actual range after processing
                chart.NSeries.Add("&Data.Value", true);          // Values series
                chart.NSeries.CategoryData = "&Data.Category"; // X‑axis categories

                // Smart marker for the chart title – will be replaced by the variable below
                chart.Title.Text = "&=Data.Title";

                // -----------------------------
                // 4. Set up WorkbookDesigner and bind the data source
                // -----------------------------
                WorkbookDesigner designer = new WorkbookDesigner(workbook);
                designer.SetDataSource("Data", dt);               // Bind the DataTable
                designer.SetDataSource("Data.Title", "Quarterly Sales"); // Title variable

                // Process smart markers – this expands the rows and updates the chart series
                designer.Process();

                // -----------------------------
                // 5. Dynamically adjust the chart title after data population
                // -----------------------------
                // Example: append the total sales amount to the title
                double total = 0;
                foreach (DataRow row in dt.Rows)
                {
                    total += Convert.ToDouble(row["Value"]);
                }

                chart.Title.Text = $"Quarterly Sales – Total: {total:C0}";

                // Optional: recalculate formulas if any
                workbook.CalculateFormula();

                // -----------------------------
                // 6. Save the result
                // -----------------------------
                string outputPath = "SmartMarkerChartResult.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}
