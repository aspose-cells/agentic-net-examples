// Title: How to add a pivot table to a new worksheet from an existing Excel file using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# create pivot table on a new worksheet from an existing workbook | define source data range for pivot table programmatically with Aspose.Cells | apply built‑in pivot table style after creating pivot in Aspose.Cells .NET | refresh and calculate pivot table data using Aspose.Cells C# example | generate sample Excel file and add pivot report with Aspose.Cells | set pivot table destination cell A3 using Aspose.Cells C#
// Tags: Aspose.Cells create pivot table .NET | pivot table source range definition Aspose.Cells | pivot table style selection Aspose.Cells | pivot data refresh Aspose.Cells | generate sample workbook with data Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace AsposeCellsPivotDemo
{
    // The C# program loads an existing Excel workbook (or creates a sample one if missing), adds a new worksheet named "PivotReport", defines a source range on the "Data" sheet, creates a pivot table called "SalesPivot" starting at cell A3, configures Category as rows, Year as columns, and Amount as summed values, applies a built‑in medium style, refreshes and calculates the pivot data, and finally saves the workbook with the new pivot table.
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output file paths
            string inputPath = "input.xlsx";
            string outputPath = "output_with_pivot.xlsx";

            // Ensure Aspose.Cells license is set if you have one.
            // License license = new License();
            // license.SetLicense("Aspose.Cells.lic");

            Workbook workbook = null;
            try
            {
                // Load existing workbook or create a new one with sample data
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    // Create a new workbook and populate sample data
                    workbook = new Workbook();
                    Worksheet dataSheet = workbook.Worksheets[0];
                    dataSheet.Name = "Data";

                    Cells cells = dataSheet.Cells;
                    // Header row
                    cells["A1"].PutValue("Category");
                    cells["B1"].PutValue("Year");
                    cells["C1"].PutValue("Amount");

                    // Sample rows
                    string[] categories = { "Fruit", "Vegetable", "Beverage" };
                    int[] years = { 2020, 2021, 2022 };
                    Random rnd = new Random();

                    int row = 2;
                    foreach (var cat in categories)
                    {
                        foreach (var yr in years)
                        {
                            cells[$"A{row}"].PutValue(cat);
                            cells[$"B{row}"].PutValue(yr);
                            cells[$"C{row}"].PutValue(rnd.Next(50, 200));
                            row++;
                        }
                    }

                    // Save the sample data workbook so the user can see it if needed
                    workbook.Save(inputPath);
                    Console.WriteLine($"Sample data workbook created at '{Path.GetFullPath(inputPath)}'.");
                }

                // Add a new worksheet that will host the pivot table
                int pivotSheetIndex = workbook.Worksheets.Add();
                Worksheet pivotSheet = workbook.Worksheets[pivotSheetIndex];
                pivotSheet.Name = "PivotReport";

                // Define the source data range (including the sheet name)
                // Assuming the data is on the first worksheet (index 0) named "Data"
                string sourceDataRange = $"=Data!A1:C{workbook.Worksheets[0].Cells.MaxDataRow + 1}";

                // Destination cell where the pivot table will start
                string destinationCell = "A3";

                // Create the pivot table
                PivotTableCollection pivotTables = pivotSheet.PivotTables;
                int pivotIndex = pivotTables.Add(sourceDataRange, destinationCell, "SalesPivot");
                PivotTable pivotTable = pivotTables[pivotIndex];

                // Add fields to the pivot table
                // Row field: Category
                pivotTable.AddFieldToArea(PivotFieldType.Row, "Category");
                // Column field: Year
                pivotTable.AddFieldToArea(PivotFieldType.Column, "Year");
                // Data field: Amount (aggregated as Sum)
                pivotTable.AddFieldToArea(PivotFieldType.Data, "Amount");

                // Apply a built‑in style to the pivot table
                pivotTable.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;

                // Refresh and calculate the pivot data
                pivotTable.RefreshData();
                pivotTable.CalculateData();

                // Save the workbook with the new pivot table
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook with pivot table saved to '{Path.GetFullPath(outputPath)}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
            finally
            {
                // Dispose of the workbook to release unmanaged resources
                workbook?.Dispose();
            }
        }
    }
}
