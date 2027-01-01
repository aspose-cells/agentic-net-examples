using System;
using System.IO;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.Charts;

namespace AsposeCellsPivotChartDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            const string inputFile = "SalesData.xlsx";
            const string outputFile = "PivotChartOutput.xlsx";

            // Optional: set license if available
            // var license = new License();
            // license.SetLicense("Aspose.Cells.lic");

            Workbook workbook = null;
            try
            {
                // Load existing workbook or create sample data
                if (File.Exists(inputFile))
                {
                    workbook = new Workbook(inputFile);
                    Console.WriteLine($"Loaded existing workbook \"{inputFile}\".");
                }
                else
                {
                    workbook = new Workbook();
                    var dataSheet = workbook.Worksheets[0];
                    dataSheet.Name = "SalesData";

                    dataSheet.Cells["A1"].PutValue("Region");
                    dataSheet.Cells["B1"].PutValue("Product");
                    dataSheet.Cells["C1"].PutValue("Date");
                    dataSheet.Cells["D1"].PutValue("SalesAmount");

                    string[] regions = { "North", "South", "East", "West" };
                    string[] products = { "Widget", "Gadget", "Doohickey" };
                    var rnd = new Random();

                    int row = 1;
                    for (int i = 0; i < 50; i++)
                    {
                        dataSheet.Cells[row, 0].PutValue(regions[rnd.Next(regions.Length)]);
                        dataSheet.Cells[row, 1].PutValue(products[rnd.Next(products.Length)]);
                        dataSheet.Cells[row, 2].PutValue(DateTime.Today.AddDays(-rnd.Next(30)));
                        dataSheet.Cells[row, 3].PutValue(rnd.Next(100, 1000));
                        row++;
                    }

                    workbook.Save(inputFile, SaveFormat.Xlsx);
                    Console.WriteLine($"Created sample sales data workbook \"{inputFile}\".");
                }

                // -------------------------------------------------
                // Step 1: Create a Pivot Table based on the sales data
                // -------------------------------------------------
                var sourceSheet = workbook.Worksheets["SalesData"];
                if (sourceSheet == null)
                    throw new InvalidOperationException("Source worksheet \"SalesData\" not found.");

                // Build the data range reference (e.g., =SalesData!A1:D51)
                var maxRange = sourceSheet.Cells.MaxDisplayRange;
                int startRow = maxRange.FirstRow;
                int startCol = maxRange.FirstColumn;
                int endRow = startRow + maxRange.RowCount - 1;
                int endCol = startCol + maxRange.ColumnCount - 1;
                string dataRangeRef = $"=SalesData!{CellReference(startRow, startCol)}:{CellReference(endRow, endCol)}";

                // Add a worksheet to host the pivot table and chart
                var pivotSheet = workbook.Worksheets[workbook.Worksheets.Add()];
                pivotSheet.Name = "PivotAndChart";

                // Add the pivot table (classic overload for simplicity)
                var pivots = pivotSheet.PivotTables;
                int pivotIndex = pivots.Add(dataRangeRef, "A3", "SalesPivot");
                var pivot = pivots[pivotIndex];

                // Configure fields
                pivot.AddFieldToArea(PivotFieldType.Row, "Region");
                pivot.AddFieldToArea(PivotFieldType.Column, "Product");
                pivot.AddFieldToArea(PivotFieldType.Data, "SalesAmount");

                // Apply a style (optional)
                pivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;

                // Refresh data and calculate
                pivot.RefreshData();
                pivot.CalculateData();

                // -------------------------------------------------
                // Step 2: Create a Pivot Chart based on the pivot table
                // -------------------------------------------------
                int chartIndex = pivotSheet.Charts.Add(ChartType.Column, 15, 0, 35, 10);
                var chart = pivotSheet.Charts[chartIndex];

                // Build chart data range covering the pivot table area
                string chartDataRange = $"={pivotSheet.Name}!{CellReference(pivot.RowRange.StartRow, pivot.RowRange.StartColumn)}:{CellReference(pivot.ColumnRange.EndRow, pivot.ColumnRange.EndColumn)}";
                chart.NSeries.Add(chartDataRange, true);

                // Chart formatting
                chart.Title.Text = "Sales Summary Pivot Chart";
                chart.Title.Font.IsBold = true;
                chart.Legend.Position = LegendPositionType.Right;
                chart.PlotArea.Area.ForegroundColor = Color.LightYellow;

                // -------------------------------------------------
                // Step 3: Save the workbook
                // -------------------------------------------------
                workbook.Save(outputFile, SaveFormat.Xlsx);
                Console.WriteLine($"Pivot table and chart created successfully. Output saved to \"{outputFile}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
            finally
            {
                workbook?.Dispose();
            }
        }

        /// <summary>
        /// Converts zero‑based row/column indexes to an Excel cell reference (e.g., 0,0 => "A1").
        /// </summary>
        private static string CellReference(int rowIndex, int columnIndex)
        {
            // Column letters
            string columnLetter = "";
            int dividend = columnIndex + 1;
            while (dividend > 0)
            {
                int modulo = (dividend - 1) % 26;
                columnLetter = Convert.ToChar('A' + modulo) + columnLetter;
                dividend = (dividend - modulo) / 26;
            }

            // Row number (Excel rows start at 1)
            int rowNumber = rowIndex + 1;
            return $"{columnLetter}{rowNumber}";
        }
    }
}