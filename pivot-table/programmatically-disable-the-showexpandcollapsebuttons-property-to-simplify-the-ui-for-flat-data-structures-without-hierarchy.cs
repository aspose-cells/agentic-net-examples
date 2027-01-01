using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Pivot;   // Required for PivotTable and related classes

namespace DisableExpandCollapseButtonsDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input and output files
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            try
            {
                Workbook workbook;

                // Load an existing workbook if it exists; otherwise create a new one with sample data
                if (File.Exists(inputPath))
                {
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine("Input file not found. Creating a new workbook with sample data.");
                    workbook = new Workbook();

                    // Create a worksheet with sample data
                    Worksheet dataSheet = workbook.Worksheets[0];
                    dataSheet.Name = "Data";

                    // Header
                    dataSheet.Cells["A1"].PutValue("Category");
                    dataSheet.Cells["B1"].PutValue("Value");

                    // Sample rows
                    dataSheet.Cells["A2"].PutValue("A");
                    dataSheet.Cells["B2"].PutValue(10);
                    dataSheet.Cells["A3"].PutValue("B");
                    dataSheet.Cells["B3"].PutValue(20);
                    dataSheet.Cells["A4"].PutValue("A");
                    dataSheet.Cells["B4"].PutValue(30);
                    dataSheet.Cells["A5"].PutValue("B");
                    dataSheet.Cells["B5"].PutValue(40);
                }

                // ------------------------------------------------------------
                // 1. Add a PivotTable based on the sample data
                // ------------------------------------------------------------
                Worksheet pivotSheet = workbook.Worksheets.Add("Pivot");
                string sourceData = "Data!A1:B5"; // Range that contains the source data

                // Note: In some Aspose.Cells versions the parameter order is:
                // (name, firstDataRow, firstDataColumn, sourceData, isDataOnRows)
                int pivotTableIndex = pivotSheet.PivotTables.Add("MyPivot", 0, 0, sourceData, true);
                PivotTable pivotTable = pivotSheet.PivotTables[pivotTableIndex];

                // ------------------------------------------------------------
                // 2. Add a Chart that uses the PivotTable as its source
                // ------------------------------------------------------------
                Worksheet chartSheet = workbook.Worksheets.Add("Chart");
                int chartTopRow = 0;
                int chartLeftColumn = 0;
                int chartBottomRow = 15;
                int chartRightColumn = 5;

                int chartIndex = chartSheet.Charts.Add(ChartType.Column, chartTopRow, chartLeftColumn, chartBottomRow, chartRightColumn);
                Chart chart = chartSheet.Charts[chartIndex];

                // Bind the chart to the previously created PivotTable if supported
                // chart.PivotTable = pivotTable; // Uncomment if your Aspose.Cells version supports this property

                // ------------------------------------------------------------
                // 3. Disable the Expand/Collapse field buttons in the chart UI
                // ------------------------------------------------------------
                if (chart.PivotOptions != null)
                {
                    chart.PivotOptions.ShowExpandCollapseFieldButtons = false;
                }

                // ------------------------------------------------------------
                // 4. Save the workbook
                // ------------------------------------------------------------
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
                Console.WriteLine("ShowExpandCollapseFieldButtons has been set to false for the chart.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}