using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Pivot;
using Aspose.Cells.Tables;   // For ListObject and TableStyleType

namespace AsposeCellsPivotChartDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            const string outputPath = "PivotChartDashboard.xlsx";

            Workbook workbook = null;

            try
            {
                // -------------------------------------------------
                // 1. Prepare source data on the first worksheet
                // -------------------------------------------------
                workbook = new Workbook();
                Worksheet dataSheet = workbook.Worksheets[0];
                dataSheet.Name = "Data";

                Cells cells = dataSheet.Cells;

                // Header row
                cells["A1"].PutValue("Region");
                cells["B1"].PutValue("Category");
                cells["C1"].PutValue("Sales");
                cells["D1"].PutValue("Quantity");

                // Sample data (20 rows)
                string[] regions = { "North", "South", "East", "West" };
                string[] categories = { "Furniture", "Technology", "Office Supplies" };
                Random rnd = new Random();

                for (int i = 0; i < 20; i++)
                {
                    int row = i + 2; // Data starts at row 2
                    cells[$"A{row}"].PutValue(regions[rnd.Next(regions.Length)]);
                    cells[$"B{row}"].PutValue(categories[rnd.Next(categories.Length)]);
                    cells[$"C{row}"].PutValue(Math.Round(rnd.NextDouble() * 1000, 2));
                    cells[$"D{row}"].PutValue(rnd.Next(1, 20));
                }

                // -------------------------------------------------
                // 2. Convert the data range into a Table (ListObject)
                // -------------------------------------------------
                string tableSource = "A1:D21";
                int tableIndex = dataSheet.ListObjects.Add("SalesTable", tableSource, true);
                ListObject salesTable = dataSheet.ListObjects[tableIndex];
                salesTable.TableStyleType = TableStyleType.TableStyleMedium9;

                // -------------------------------------------------
                // 3. Create a Pivot Table based on the Table
                // -------------------------------------------------
                string pivotDestination = "F3";
                int pivotIndex = dataSheet.PivotTables.Add(salesTable.DataRange.RefersTo, pivotDestination, "SalesPivot");
                PivotTable pivotTable = dataSheet.PivotTables[pivotIndex];

                // Configure Pivot fields
                pivotTable.AddFieldToArea(PivotFieldType.Row, "Region");
                pivotTable.AddFieldToArea(PivotFieldType.Column, "Category");
                pivotTable.AddFieldToArea(PivotFieldType.Data, "Sales");
                pivotTable.AddFieldToArea(PivotFieldType.Data, "Quantity");

                // Apply a style to the pivot table
                pivotTable.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium10;

                // Refresh and calculate the pivot data (use updated API)
                pivotTable.PivotCache.Refresh();
                pivotTable.CalculateData();

                // -------------------------------------------------
                // 4. Create a Dashboard sheet and add a Pivot Chart
                // -------------------------------------------------
                Worksheet dashboardSheet = workbook.Worksheets.Add("Dashboard");

                // Add a clustered column chart
                int chartIndex = dashboardSheet.Charts.Add(ChartType.Column, 1, 1, 20, 10);
                Chart pivotChart = dashboardSheet.Charts[chartIndex];

                // Set chart title
                pivotChart.Title.Text = "Sales by Region and Category";

                // Build data range for the series from the pivot table's data area
                CellArea dataArea = pivotTable.DataBodyRange;
                string dataRange = $"'{dataSheet.Name}'!{CellAreaToAddress(dataArea)}";
                pivotChart.NSeries.Add(dataRange, true);

                // Set category (X‑axis) labels from the pivot table's row area
                CellArea rowArea = pivotTable.RowRange;
                string categoryRange = $"'{dataSheet.Name}'!{CellAreaToAddress(rowArea)}";
                pivotChart.NSeries.CategoryData = categoryRange;

                // Adjust chart appearance
                pivotChart.Legend.Position = LegendPositionType.Right;
                // Hide plot area border (use Border property)
                pivotChart.PlotArea.Border.IsVisible = false;

                // -------------------------------------------------
                // 5. Save the workbook
                // -------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
            finally
            {
                // Ensure workbook is disposed if it was created
                workbook?.Dispose();
            }
        }

        /// <summary>
        /// Converts a CellArea to an Excel address string (e.g., "A1:D10").
        /// </summary>
        private static string CellAreaToAddress(CellArea area)
        {
            string startCell = CellsHelper.CellIndexToName(area.StartRow, area.StartColumn);
            string endCell = CellsHelper.CellIndexToName(area.EndRow, area.EndColumn);
            return $"{startCell}:{endCell}";
        }
    }
}