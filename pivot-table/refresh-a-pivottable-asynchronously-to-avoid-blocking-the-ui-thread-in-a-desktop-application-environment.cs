// Title: Asynchronously refresh an Aspose.Cells PivotTable in a C# desktop application to keep the UI responsive
// Common Searches: C# how to refresh an Aspose.Cells PivotTable without blocking the UI thread | run Aspose.Cells pivot table refresh on a background thread using Task.Run | asynchronous PivotTableRefreshOption example for Windows Forms app | refresh Excel pivot cache with Aspose.Cells in a .NET async method | avoid UI freeze when updating pivot table data with Aspose.Cells C#
// Tags: asynchronous Aspose.Cells PivotTable refresh | Task.Run pivot cache update C# | PivotTableRefreshOption background processing | non‑blocking Excel pivot refresh .NET | desktop application pivot table async

using System;
using System.IO;
using System.Threading.Tasks;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace AsposeCellsPivotAsyncRefresh
{
    // The sample loads or creates a workbook, modifies source cells, then calls an async method that runs PivotTable.Refresh with a PivotTableRefreshOption on a thread‑pool thread via Task.Run, keeping the UI thread responsive, and finally saves the refreshed workbook.
    class Program
    {
        // Entry point – async Main requires C# 7.1 or later
        static async Task Main(string[] args)
        {
            // Paths for the workbook – adjust as needed
            string inputPath = "PivotData.xlsx";
            string outputPath = "PivotData_Refreshed.xlsx";

            try
            {
                // Ensure we have a workbook with data and a pivot table.
                // If the input file does not exist we create it programmatically.
                Workbook workbook;
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    workbook = CreateSampleWorkbook();
                    workbook.Save(inputPath);
                    Console.WriteLine($"Sample workbook created at '{Path.GetFullPath(inputPath)}'.");
                }

                // Get the first worksheet (contains the data) and the worksheet that holds the pivot.
                Worksheet dataSheet = workbook.Worksheets[0];
                Worksheet pivotSheet = workbook.Worksheets[1];

                // Locate the pivot table (assumes only one pivot table exists)
                if (pivotSheet.PivotTables.Count == 0)
                {
                    Console.WriteLine("No pivot tables found in the workbook.");
                    return;
                }

                PivotTable pivot = pivotSheet.PivotTables[0];

                // Simulate a change in the source data that requires a refresh.
                // For this demo we simply change a few cell values.
                dataSheet.Cells["C2"].PutValue(999);
                dataSheet.Cells["C5"].PutValue(888);
                Console.WriteLine("Source data modified – refresh required.");

                // Perform the refresh asynchronously so the UI thread (or console thread) stays responsive.
                await RefreshPivotTableAsync(pivot);

                // Save the refreshed workbook.
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved after refresh to '{Path.GetFullPath(outputPath)}'.");
            }
            catch (Exception ex)
            {
                // Do not hide failures – report the full exception.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.ToString());
            }
        }

        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();
            // Sheet1 – source data
            Worksheet dataWs = wb.Worksheets[0];
            dataWs.Name = "Data";

            // Populate sample data
            // Headers
            dataWs.Cells["A1"].PutValue("Product");
            dataWs.Cells["B1"].PutValue("Region");
            dataWs.Cells["C1"].PutValue("Sales");

            // Rows
            string[,] rows = new string[,]
            {
                { "Apple",  "North", "1200" },
                { "Apple",  "South", "1500" },
                { "Banana", "North", "800"  },
                { "Banana", "South", "950"  },
                { "Cherry", "North", "400"  },
                { "Cherry", "South", "600"  }
            };

            for (int i = 0; i < rows.GetLength(0); i++)
            {
                dataWs.Cells[i + 1, 0].PutValue(rows[i, 0]);
                dataWs.Cells[i + 1, 1].PutValue(rows[i, 1]);
                dataWs.Cells[i + 1, 2].PutValue(Convert.ToDouble(rows[i, 2]));
            }

            // Sheet2 – pivot table container
            Worksheet pivotWs = wb.Worksheets.Add("Pivot");
            // Add pivot table: source range A1:C7, destination top‑left cell D3
            int pivotIndex = pivotWs.PivotTables.Add("=Data!A1:C7", "D3", "SalesPivot");
            PivotTable pt = pivotWs.PivotTables[pivotIndex];

            // Configure fields
            pt.AddFieldToArea(PivotFieldType.Row, "Product");
            pt.AddFieldToArea(PivotFieldType.Column, "Region");
            pt.AddFieldToArea(PivotFieldType.Data, "Sales");

            // Apply a simple style
            pt.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;

            // Initial refresh so the pivot shows data immediately
            pt.RefreshData();
            pt.CalculateData();

            return wb;
        }

        /// <summary>
        /// Refreshes the supplied pivot table on a background thread.
        /// Uses the modern Refresh API with a PivotTableRefreshOption.
        /// </summary>
        /// <param name="pivot">The pivot table to refresh.</param>
        private static async Task RefreshPivotTableAsync(PivotTable pivot)
        {
            if (pivot == null) throw new ArgumentNullException(nameof(pivot));

            // The refresh operation may be CPU‑intensive for large data sets,
            // so we off‑load it to a thread‑pool thread.
            await Task.Run(() =>
            {
                // Prepare refresh options – default values are fine for most scenarios.
                PivotTableRefreshOption refreshOption = new PivotTableRefreshOption();

                // Refresh the pivot cache from the data source.
                // This method also recalculates the pivot layout.
                PivotRefreshState state = pivot.Refresh(refreshOption);

                // Optionally, you can call CalculateData() if you used the older RefreshData method.
                // In this case Refresh already performed calculation, so it is not required.
                // pivot.CalculateData();

                // You can inspect the returned state for success/failure if needed.
                if (state != PivotRefreshState.Success)
                {
                    Console.WriteLine($"Pivot refresh completed with state: {state}");
                }
                else
                {
                    Console.WriteLine("Pivot refresh completed successfully.");
                }
            });
        }
    }
}
