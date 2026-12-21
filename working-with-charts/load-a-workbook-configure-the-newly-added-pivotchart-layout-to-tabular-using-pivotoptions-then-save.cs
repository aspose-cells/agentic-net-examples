// Title: Generate a PivotTable with Tabular layout, attach a PivotChart, and save the Excel file using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set pivot table to tabular form before creating chart | How to link a PivotChart to a PivotTable programmatically with Aspose.Cells | Create and save an Excel workbook with a column PivotChart using Aspose.Cells .NET | C# example for adding a PivotChart to an existing worksheet in Aspose.Cells | Aspose.Cells tutorial for building a pivot table from range A1:C5 and exporting to XLSX
// Tags: Aspose.Cells pivot table tabular layout C# | Aspose.Cells create pivot chart linked to pivot table | Aspose.Cells save workbook as xlsx C# | Aspose.Cells add column chart from pivot data | Aspose.Cells configure pivot fields row column data

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Pivot;

namespace PivotChartLayoutDemo
{
    // The sample loads or creates an Excel workbook, builds a PivotTable from A1:C5, switches the table to Tabular form, adds a column PivotChart linked to that table, and saves the result as an XLSX file using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths (adjust as needed)
            string inputPath = "InputData.xlsx";
            string outputPath = "PivotChartTabularLayout.xlsx";

            try
            {
                Workbook workbook;

                // Load existing workbook or create a new one with sample data
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    workbook = new Workbook();
                    Worksheet ws = workbook.Worksheets[0];
                    ws.Name = "Sheet1";

                    // Sample data for the pivot table (A1:C5)
                    ws.Cells["A1"].PutValue("Category");
                    ws.Cells["B1"].PutValue("SubCategory");
                    ws.Cells["C1"].PutValue("Amount");

                    ws.Cells["A2"].PutValue("Food");
                    ws.Cells["B2"].PutValue("Fruit");
                    ws.Cells["C2"].PutValue(120);

                    ws.Cells["A3"].PutValue("Food");
                    ws.Cells["B3"].PutValue("Vegetable");
                    ws.Cells["C3"].PutValue(80);

                    ws.Cells["A4"].PutValue("Beverage");
                    ws.Cells["B4"].PutValue("Tea");
                    ws.Cells["C4"].PutValue(50);

                    ws.Cells["A5"].PutValue("Beverage");
                    ws.Cells["B5"].PutValue("Coffee");
                    ws.Cells["C5"].PutValue(70);
                }

                Worksheet worksheet = workbook.Worksheets[0];

                // ------------------------------------------------------------
                // 1. Create a PivotTable based on the source data in the sheet
                // ------------------------------------------------------------
                var ptOptions = new PivotTableCreateOptions(); // default options
                // Destination cell E3
                int pivotTableIndex = worksheet.PivotTables.Add("Sheet1!A1:C5", "E3", "PivotTable1");
                PivotTable pivotTable = worksheet.PivotTables[pivotTableIndex];

                // Add fields to the PivotTable
                // Row field – first column (index 0)
                // Column field – second column (index 1)
                // Data field – third column (index 2)
                pivotTable.AddFieldToArea(PivotFieldType.Row, 0);
                pivotTable.AddFieldToArea(PivotFieldType.Column, 1);
                pivotTable.AddFieldToArea(PivotFieldType.Data, 2);

                // Refresh cache and calculate the PivotTable
                pivotTable.PivotCache.Refresh();
                pivotTable.CalculateData();

                // ------------------------------------------------------------
                // 2. Set the PivotTable layout to Tabular form
                // ------------------------------------------------------------
                pivotTable.ShowInTabularForm();

                // ------------------------------------------------------------
                // 3. Add a PivotChart that uses the newly created PivotTable
                // ------------------------------------------------------------
                // Create a column chart (you can choose any ChartType you need)
                int chartIndex = worksheet.Charts.Add(ChartType.Column, 15, 0, 30, 15);
                Chart pivotChart = worksheet.Charts[chartIndex];

                // Link the chart to the PivotTable
                pivotChart.PivotSource = pivotTable.Name;

                // ------------------------------------------------------------
                // 4. Save the workbook
                // ------------------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (FileNotFoundException fnfEx)
            {
                Console.WriteLine("File not found:");
                Console.WriteLine(fnfEx.Message);
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
