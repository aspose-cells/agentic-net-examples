// Title: Add custom X and Y axis titles to a PivotChart and enable PivotOptions drop zones in an XLSX workbook using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set category axis title on PivotChart | Enable drop zones on a PivotChart with PivotOptions in Aspose.Cells | Create a PivotTable and linked PivotChart with custom axis labels using .NET | Save an XLSX workbook that contains a PivotChart with axis titles in Aspose.Cells | Aspose.Cells example for customizing PivotChart axis text
// Tags: pivot chart axis title customization Aspose.Cells | configure PivotOptions drop zones C# | create pivot table linked chart Aspose.Cells | save workbook with pivot chart XLSX | Aspose.Cells chart axis label setting

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Pivot;

namespace AsposeCellsPivotChartAxisTitle
{
    // The sample loads or creates an XLSX workbook, builds a PivotTable from sample data, adds a linked PivotChart, sets visible custom titles for the category (X) and value (Y) axes, configures PivotOptions to show drop‑zone controls, and saves the workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust as needed or pass via command‑line arguments
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            try
            {
                // Ensure the input file exists; if not, create a simple workbook with sample data
                if (!File.Exists(inputPath))
                {
                    CreateSampleWorkbook(inputPath);
                    Console.WriteLine($"Sample input workbook created at '{inputPath}'.");
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Worksheet sheet = workbook.Worksheets[0];

                // -------------------------------------------------
                // 1. Prepare data for the PivotTable (if the sheet is empty)
                // -------------------------------------------------
                if (sheet.Cells.MaxDataRow < 0)
                {
                    PopulateSampleData(sheet);
                    Console.WriteLine("Sample data populated for PivotTable.");
                }

                // -------------------------------------------------
                // 2. Add a PivotTable
                // -------------------------------------------------
                // Define the source range (A1:C5) – adjust if your data range differs
                string sourceRange = "=A1:C5";
                // Destination cell for the PivotTable
                string destinationCell = "E1";
                // Add the PivotTable to the worksheet
                int pivotIndex = sheet.PivotTables.Add(sourceRange, destinationCell, "PivotTable1");
                PivotTable pivotTable = sheet.PivotTables[pivotIndex];

                // Configure fields: Row – first column, Column – second column, Data – third column
                pivotTable.AddFieldToArea(PivotFieldType.Row, 0);      // Column A
                pivotTable.AddFieldToArea(PivotFieldType.Column, 1);   // Column B
                pivotTable.AddFieldToArea(PivotFieldType.Data, 2);     // Column C

                // Refresh and calculate the PivotTable data
                pivotTable.RefreshData();
                pivotTable.CalculateData();

                // -------------------------------------------------
                // 3. Add a PivotChart linked to the PivotTable
                // -------------------------------------------------
                // Position the chart (row, column, row2, column2)
                int chartIndex = sheet.Charts.Add(ChartType.Column, 10, 0, 25, 15);
                Chart chart = sheet.Charts[chartIndex];

                // Link the chart to the PivotTable
                chart.PivotSource = "PivotTable1";

                // -------------------------------------------------
                // 4. Set custom axis titles
                // -------------------------------------------------
                // Category (X) axis title
                chart.CategoryAxis.Title.Text = "Custom Category Axis";
                chart.CategoryAxis.Title.IsVisible = true;

                // Value (Y) axis title
                chart.ValueAxis.Title.Text = "Custom Value Axis";
                chart.ValueAxis.Title.IsVisible = true;

                // -------------------------------------------------
                // 5. Demonstrate usage of PivotOptions (optional but requested)
                // -------------------------------------------------
                PivotOptions pivotOptions = chart.PivotOptions;
                pivotOptions.DropZonesVisible = true;          // Show pivot controls on the chart
                pivotOptions.DropZoneCategories = true;
                pivotOptions.DropZoneData = true;
                pivotOptions.DropZoneFilter = true;
                pivotOptions.DropZoneSeries = true;
                pivotOptions.ShowExpandCollapseFieldButtons = true;

                // -------------------------------------------------
                // 6. Save the workbook
                // -------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        private static void CreateSampleWorkbook(string path)
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            PopulateSampleData(ws);
            wb.Save(path, SaveFormat.Xlsx);
        }

        /// <summary>
        /// Populates the worksheet with sample data suitable for a PivotTable.
        /// Columns: Category, SubCategory, Amount
        /// </summary>
        private static void PopulateSampleData(Worksheet ws)
        {
            Cells cells = ws.Cells;

            // Header row
            cells["A1"].PutValue("Category");
            cells["B1"].PutValue("SubCategory");
            cells["C1"].PutValue("Amount");

            // Sample rows
            string[,] data = new string[,]
            {
                { "Fruit", "Apple", "120" },
                { "Fruit", "Banana", "80" },
                { "Fruit", "Apple", "150" },
                { "Vegetable", "Carrot", "200" },
                { "Vegetable", "Broccoli", "180" },
                { "Vegetable", "Carrot", "220" }
            };

            for (int i = 0; i < data.GetLength(0); i++)
            {
                int row = i + 2; // Data starts at row 2
                cells[$"A{row}"].PutValue(data[i, 0]);
                cells[$"B{row}"].PutValue(data[i, 1]);
                cells[$"C{row}"].PutValue(int.Parse(data[i, 2]));
            }
        }
    }
}
