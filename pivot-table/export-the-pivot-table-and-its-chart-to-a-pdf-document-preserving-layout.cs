// Title: Export a PivotTable and its linked chart to a PDF file using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells export pivot table and chart to PDF preserving layout | How to save an Excel workbook with a pivot table and chart as a single‑page PDF in .NET | Aspose.Cells PdfSaveOptions one page per sheet with pivot chart example | Generate PDF from Excel that contains a pivot table and column chart using C# | Export pivot table and associated chart to PDF with Aspose.Cells API
// Tags: Aspose.Cells PdfSaveOptions one-page-per-sheet | PivotTable creation with Aspose.Cells C# | Column chart linked to pivot table Aspose.Cells | Refresh pivot cache Aspose.Cells before saving | Export workbook as PDF preserving chart layout

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;

namespace ExportPivotAndChartToPdf
{
    // The example creates a workbook with sample sales data, builds a PivotTable, adds a column chart that uses the same source range, configures PdfSaveOptions to generate one page per sheet, refreshes the pivot cache, and saves the workbook as a PDF file that retains the layout of both the pivot table and the chart.
    class Program
    {
        static void Main(string[] args)
        {
            const string outputPdf = "PivotAndChart.pdf";

            try
            {
                // ------------------------------------------------------------
                // 1. Create a workbook and populate it with sample data
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Header row
                cells["A1"].PutValue("Region");
                cells["B1"].PutValue("Product");
                cells["C1"].PutValue("Sales");

                // Sample data (20 rows)
                string[] regions = { "North", "South", "East", "West" };
                string[] products = { "Laptop", "Phone", "Tablet" };
                Random rnd = new Random();

                int row = 1;
                for (int i = 0; i < 20; i++)
                {
                    cells[row, 0].PutValue(regions[rnd.Next(regions.Length)]);
                    cells[row, 1].PutValue(products[rnd.Next(products.Length)]);
                    cells[row, 2].PutValue(rnd.Next(1000, 5000));
                    row++;
                }

                // ------------------------------------------------------------
                // 2. Add a PivotTable based on the data range
                // ------------------------------------------------------------
                string sourceData = $"A1:C{row}";
                int destRow = 2; // zero‑based index for row 3 (E3)
                int destCol = 4; // zero‑based index for column E

                PivotTableCreateOptions ptOptions = new PivotTableCreateOptions
                {
                    // Preserve classic behavior of the obsolete overload
                    IsXlsClassic = true
                };

                // In recent Aspose.Cells versions Add returns the created PivotTable directly
                PivotTable pivotTable = sheet.PivotTables.Add(sourceData, destRow, destCol, ptOptions);

                // Add fields: Region (row), Product (column), Sales (data)
                pivotTable.AddFieldToArea(PivotFieldType.Row, 0);      // Region
                pivotTable.AddFieldToArea(PivotFieldType.Column, 1);   // Product
                pivotTable.AddFieldToArea(PivotFieldType.Data, 2);    // Sales

                // The default aggregation for data fields is Sum, so explicit setting is optional.
                //pivotTable.DataFields[0].Function = PivotSummaryType.Sum;

                // Refresh the pivot cache and calculate data
                pivotTable.PivotCache.Refresh();
                pivotTable.CalculateData();

                // ------------------------------------------------------------
                // 3. Add a chart that uses the PivotTable as its data source
                // ------------------------------------------------------------
                int chartIndex = sheet.Charts.Add(ChartType.Column, 15, 0, 30, 10);
                Chart chart = sheet.Charts[chartIndex];
                chart.Title.Text = "Sales by Region and Product";

                // Use the same source data range for the chart series
                chart.NSeries.Add(sourceData, true);

                // ------------------------------------------------------------
                // 4. Save the workbook as PDF preserving layout (pivot + chart)
                // ------------------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = true
                };

                workbook.Save(outputPdf, pdfOptions);

                Console.WriteLine($"PDF file '{outputPdf}' has been created successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while exporting the pivot table and chart to PDF:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
