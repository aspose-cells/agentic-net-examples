// Title: Save an Aspose.Cells workbook with a pivot table to a specified file path using C#
// Common Searches: C# Aspose.Cells save workbook after adding pivot table to a specific folder | Aspose.Cells pivot table refresh and save to custom file location in .NET | How to export pivot table results to a new Excel file using Aspose.Cells C# | Command line arguments for input and output paths with Aspose.Cells pivot example | Saving pivot table workbook as XLSX with Aspose.Cells SaveFormat in C#
// Tags: Aspose.Cells pivot table refresh calculate | Aspose.Cells SaveFormat.Xlsx implementation | Aspose.Cells command line file path handling | C# create pivot table and export to Excel | Aspose.Cells workbook output to custom directory

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace AsposeCellsPivotSaveDemo
{
    // The example loads or creates a workbook, adds a pivot table, refreshes and calculates its data, and then saves the workbook to a user‑specified output path using the SaveFormat.Xlsx option in Aspose.Cells for C#.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths.
            // If arguments are supplied, use them; otherwise use default names in the executable directory.
            string inputPath = args.Length > 0 ? args[0] : Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "SampleData.xlsx");
            string outputPath = args.Length > 1 ? args[1] : Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "PivotResult.xlsx");

            try
            {
                Workbook workbook;

                // Load existing workbook if it exists; otherwise create a new one and populate sample data.
                if (File.Exists(inputPath))
                {
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine($"Input file not found. Creating a new workbook with sample data.");
                    workbook = new Workbook();
                    PopulateSampleData(workbook);
                }

                // Access the first worksheet.
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Define the source data range for the pivot table.
                // Assuming data occupies A1:C9 (headers in row 1, data rows 2‑9).
                string sourceRange = "=Sheet1!A1:C9";

                // Define the destination cell where the pivot table will be placed.
                string destinationCell = "E5";

                // Add a pivot table to the worksheet.
                Console.WriteLine("Adding pivot table...");
                PivotTableCollection pivots = sheet.PivotTables;
                int pivotIndex = pivots.Add(sourceRange, destinationCell, "DemoPivot");
                PivotTable pivot = pivots[pivotIndex];

                // Add fields to the pivot table.
                // Row field: Fruit (column 0)
                // Column field: Year (column 1)
                // Data field: Amount (column 2)
                pivot.AddFieldToArea(PivotFieldType.Row, 0);      // Fruit
                pivot.AddFieldToArea(PivotFieldType.Column, 1);   // Year
                pivot.AddFieldToArea(PivotFieldType.Data, 2);     // Amount

                // Optional: set a style for better visual appearance.
                pivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;

                // Refresh the pivot cache and calculate the pivot data.
                Console.WriteLine("Refreshing and calculating pivot data...");
                pivot.RefreshData();
                pivot.CalculateData();

                // Save the modified workbook to the specified output path.
                Console.WriteLine($"Saving workbook to \"{outputPath}\"...");
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine("Workbook saved successfully.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        /// <param name="workbook">The workbook to populate.</param>
        private static void PopulateSampleData(Workbook workbook)
        {
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Header row
            cells["A1"].PutValue("Fruit");
            cells["B1"].PutValue("Year");
            cells["C1"].PutValue("Amount");

            // Sample rows
            string[] fruits = { "Apple", "Banana", "Cherry", "Apple", "Banana", "Cherry", "Apple", "Banana" };
            int[] years =   { 2020,   2020,    2020,    2021,   2021,    2021,    2022,   2022 };
            double[] amounts = { 50, 60, 70, 80, 90, 100, 110, 120 };

            for (int i = 0; i < fruits.Length; i++)
            {
                int row = i + 2; // Data starts at row 2 (index 1)
                cells[row, 0].PutValue(fruits[i]);   // Column A
                cells[row, 1].PutValue(years[i]);    // Column B
                cells[row, 2].PutValue(amounts[i]);  // Column C
            }
        }
    }
}
