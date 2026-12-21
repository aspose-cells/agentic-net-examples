// Title: Refresh an Excel pivot table after modifying source data with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# refresh pivot table after updating source worksheet range | How to programmatically refresh pivot cache in Excel using Aspose.Cells .NET | C# example for RefreshData and CalculateData on Aspose.Cells pivot tables | Update Excel sales data and recalculate pivot table with Aspose.Cells API | Refresh pivot table data without reopening workbook using Aspose.Cells
// Tags: Aspose.Cells RefreshData API | Aspose.Cells CalculateData method | programmatic pivot cache refresh .NET | Excel pivot table update C# Aspose.Cells | modify source worksheet range Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace RefreshPivotTableDemo
{
    // The sample loads or creates a workbook, updates sales values in the source sheet, locates the first pivot table, refreshes its cache with RefreshData, recalculates it with CalculateData, and saves the workbook, demonstrating how to programmatically refresh a pivot table after source data changes using Aspose.Cells for .NET.
    class Program
    {
        // Input and output file names
        private const string InputFile = "PivotSource.xlsx";
        private const string OutputFile = "PivotRefreshed.xlsx";

        static void Main(string[] args)
        {
            try
            {
                // Load workbook if it exists; otherwise create a sample workbook with data and a pivot table
                Workbook workbook;
                if (File.Exists(InputFile))
                {
                    Console.WriteLine($"Loading workbook \"{InputFile}\"...");
                    workbook = new Workbook(InputFile);
                }
                else
                {
                    Console.WriteLine($"Input file \"{InputFile}\" not found. Creating a sample workbook.");
                    workbook = CreateSampleWorkbook();
                }

                // Get the first worksheet (source data) and the worksheet that contains the pivot table
                Worksheet sourceSheet = workbook.Worksheets[0];
                Worksheet pivotSheet = workbook.Worksheets[1]; // pivot table is placed on the second sheet in the sample

                // -----------------------------------------------------------------
                // 1. Modify the underlying source data range
                // -----------------------------------------------------------------
                // For demonstration, increase all sales values by 10%
                Cells sourceCells = sourceSheet.Cells;
                // Assuming data range is A1:B5 (header + 4 rows)
                for (int row = 1; row <= 4; row++) // skip header row (row 0)
                {
                    double currentValue = sourceCells[row, 1].DoubleValue; // column B (index 1) holds sales
                    double newValue = currentValue * 1.10;
                    sourceCells[row, 1].PutValue(newValue);
                    Console.WriteLine($"Row {row + 1} sales updated from {currentValue} to {newValue}");
                }

                // -----------------------------------------------------------------
                // 2. Refresh the pivot table data
                // -----------------------------------------------------------------
                // Locate the pivot table (assumes only one pivot table on the sheet)
                if (pivotSheet.PivotTables.Count == 0)
                {
                    Console.WriteLine("No pivot tables found on the pivot sheet. Exiting.");
                    return;
                }

                PivotTable pivotTable = pivotSheet.PivotTables[0];

                // Option A: Use RefreshData + CalculateData (simpler)
                Console.WriteLine("Refreshing pivot cache and recalculating pivot table using RefreshData/CalculateData...");
                pivotTable.RefreshData();          // Gathers data from the modified source range into the pivot cache
                pivotTable.CalculateData();       // Calculates the pivot table based on the refreshed cache

                // Option B: Use PivotTableCalculateOption with RefreshData = true
                // (Demonstrates the alternative API)
                //PivotTableCalculateOption calcOptions = new PivotTableCalculateOption
                //{
                //    RefreshData = true
                //};
                //pivotTable.CalculateData(calcOptions);

                // -----------------------------------------------------------------
                // 3. Save the updated workbook
                // -----------------------------------------------------------------
                workbook.Save(OutputFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved as \"{OutputFile}\". Pivot table data has been refreshed.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <returns>A Workbook instance ready for pivot refresh demonstration.</returns>
        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();
            Worksheet dataSheet = wb.Worksheets[0];
            dataSheet.Name = "SourceData";

            // Populate header
            dataSheet.Cells["A1"].PutValue("Product");
            dataSheet.Cells["B1"].PutValue("Sales");

            // Sample rows
            string[] products = { "Apple", "Banana", "Cherry", "Date" };
            double[] sales = { 1200, 850, 430, 670 };

            for (int i = 0; i < products.Length; i++)
            {
                dataSheet.Cells[i + 1, 0].PutValue(products[i]); // Column A
                dataSheet.Cells[i + 1, 1].PutValue(sales[i]);   // Column B
            }

            // Add a second worksheet for the pivot table
            Worksheet pivotSheet = wb.Worksheets[wb.Worksheets.Add()];
            pivotSheet.Name = "PivotReport";

            // Define the source range (including header)
            string sourceRange = "SourceData!A1:B5";

            // Add pivot table at cell E3 on the pivot sheet
            int pivotIndex = pivotSheet.PivotTables.Add(sourceRange, "E3", "SalesPivot");
            PivotTable pt = pivotSheet.PivotTables[pivotIndex];

            // Configure pivot fields: Product as Row, Sales as Data
            pt.AddFieldToArea(PivotFieldType.Row, "Product");
            pt.AddFieldToArea(PivotFieldType.Data, "Sales");

            // Optional: set a display name for the data field
            pt.DataFields[0].DisplayName = "Total Sales";

            // Refresh and calculate to ensure the pivot is populated initially
            pt.RefreshData();
            pt.CalculateData();

            // Save the sample workbook so that the user can inspect it if desired
            string sampleFile = InputFile;
            wb.Save(sampleFile, SaveFormat.Xlsx);
            Console.WriteLine($"Sample workbook created and saved as \"{sampleFile}\".");

            return wb;
        }
    }
}
