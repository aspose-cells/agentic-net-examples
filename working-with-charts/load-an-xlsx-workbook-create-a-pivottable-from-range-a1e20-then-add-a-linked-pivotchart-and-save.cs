// Title: Create a PivotTable from range A1:E20 and attach a linked PivotChart in an XLSX workbook using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# create pivot table from A1:E20 and add a column chart linked to it | Programmatically generate a PivotChart from an existing PivotTable with Aspose.Cells .NET | Add a PivotTable and a linked PivotChart to an Excel file using Aspose.Cells in C# | Set row, column and data fields for a PivotTable and bind a chart using Aspose.Cells API | Save an XLSX workbook that contains both a PivotTable and a linked PivotChart with Aspose.Cells
// Tags: create pivot table Aspose.Cells C# | insert pivot chart linked to pivot table Aspose.Cells | configure pivot table fields Aspose.Cells API | apply pivot table style Aspose.Cells | save Excel workbook with pivot chart Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.Charts;

namespace AsposeCellsPivotChartDemo
{
    // The example loads (or creates) an XLSX workbook, reads header names, creates a PivotTable on the range A1:E20 placed at G3, assigns row, column, and data fields, applies a style, refreshes the data, then inserts a column PivotChart linked to that PivotTable, sets a chart title, and saves the workbook as output.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust as needed
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            try
            {
                // Ensure the input file exists; if not, create a simple workbook with sample data
                if (!File.Exists(inputPath))
                {
                    CreateSampleWorkbook(inputPath);
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Determine column names from the first row (A1:E1)
                string[] columnNames = new string[5];
                for (int col = 0; col < 5; col++)
                {
                    columnNames[col] = cells[0, col].StringValue;
                    if (string.IsNullOrEmpty(columnNames[col]))
                    {
                        columnNames[col] = $"Column{col + 1}";
                    }
                }

                // Create a PivotTable from A1:E20, place it starting at G3
                PivotTableCollection pivotTables = sheet.PivotTables;
                int pivotIdx = pivotTables.Add("=Sheet1!A1:E20", "G3", "MyPivotTable");
                PivotTable pivot = pivotTables[pivotIdx];

                // Add fields to the PivotTable
                pivot.AddFieldToArea(PivotFieldType.Row, columnNames[0]);      // Row field – first column
                pivot.AddFieldToArea(PivotFieldType.Column, columnNames[1]);   // Column field – second column
                pivot.AddFieldToArea(PivotFieldType.Data, columnNames[2]);     // Data field – third column

                // Optional: set a style
                pivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;

                // Refresh and calculate the PivotTable data
                pivot.RefreshData();
                pivot.CalculateData();

                // Add a PivotChart linked to the created PivotTable
                // Chart placed from row 15, column 0 to row 30, column 10
                int chartIdx = sheet.Charts.Add(ChartType.Column, 15, 0, 30, 10);
                Chart chart = sheet.Charts[chartIdx];

                // Link the chart to the PivotTable by name
                chart.PivotSource = pivot.Name;

                // Optional: set chart title
                chart.Title.Text = "Pivot Chart for MyPivotTable";

                // Save the workbook with the new PivotTable and PivotChart
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }

        // Creates a simple workbook with dummy data for demonstration purposes
        private static void CreateSampleWorkbook(string path)
        {
            try
            {
                var wb = new Workbook();
                var ws = wb.Worksheets[0];
                var cells = ws.Cells;

                // Header row
                cells[0, 0].PutValue("Category");
                cells[0, 1].PutValue("SubCategory");
                cells[0, 2].PutValue("Amount");
                cells[0, 3].PutValue("Region");
                cells[0, 4].PutValue("Date");

                // Sample data rows (A2:E21)
                for (int row = 1; row <= 20; row++)
                {
                    cells[row, 0].PutValue($"Cat{(row % 5) + 1}");
                    cells[row, 1].PutValue($"Sub{(row % 3) + 1}");
                    cells[row, 2].PutValue(10 * row);
                    cells[row, 3].PutValue($"Reg{(row % 4) + 1}");
                    cells[row, 4].PutValue(DateTime.Today.AddDays(-row));
                }

                wb.Save(path, SaveFormat.Xlsx);
            }
            catch (Exception ex)
            {
                Console.WriteLine("Failed to create sample workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
