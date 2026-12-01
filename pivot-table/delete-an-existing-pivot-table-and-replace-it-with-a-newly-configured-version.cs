// Title: Delete existing pivot tables and create a new configured pivot table in an Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# delete all pivot tables on a worksheet | Create a new pivot table after removing existing ones with Aspose.Cells for .NET | C# replace an existing pivot table in an Excel file using Aspose.Cells | How to refresh and calculate pivot table data after adding it with Aspose.Cells | Sample code for adding a pivot table to an empty worksheet using Aspose.Cells
// Tags: Aspose.Cells pivot table removal C# | Aspose.Cells create new pivot table C# | Aspose.Cells assign row column data fields | Aspose.Cells determine source data range | Aspose.Cells refresh and calculate pivot

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

// The example loads an Excel workbook (or creates a new one), removes any existing pivot tables on the first worksheet, ensures sample source data is present, adds a new pivot table named "MyPivotTable" at cell E3 using the worksheet's used range, assigns row, column, and data fields, refreshes and calculates the pivot data, and saves the result to output.xlsx.
class Program
{
    static void Main()
    {
        // Paths for input and output workbooks
        const string inputPath = "input.xlsx";
        const string outputPath = "output.xlsx";

        try
        {
            // Load the workbook (if the file does not exist, a new workbook will be created)
            Workbook workbook;
            if (System.IO.File.Exists(inputPath))
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
            }
            else
            {
                workbook = new Workbook();
                Console.WriteLine($"Input file \"{inputPath}\" not found. Created a new workbook.");
            }

            // Use the first worksheet (you can change the index or name as needed)
            Worksheet worksheet = workbook.Worksheets[0];
            Console.WriteLine($"Working with worksheet: \"{worksheet.Name}\".");

            // ------------------------------------------------------------
            // 1. Delete all existing pivot tables on the worksheet
            // ------------------------------------------------------------
            PivotTableCollection pivotTables = worksheet.PivotTables;
            if (pivotTables.Count > 0)
            {
                // Remove from the end to avoid index shifting
                for (int i = pivotTables.Count - 1; i >= 0; i--)
                {
                    string ptName = pivotTables[i].Name;
                    pivotTables.RemoveAt(i);
                    Console.WriteLine($"Removed existing pivot table \"{ptName}\" at index {i}.");
                }
            }
            else
            {
                Console.WriteLine("No existing pivot tables found to delete.");
            }

            // ------------------------------------------------------------
            // 2. Ensure source data exists for the new pivot table
            // ------------------------------------------------------------
            // For demonstration, we will create a simple data table if it is empty.
            // Data range: A1:C5
            Cells cells = worksheet.Cells;
            if (cells.MaxDataRow < 1) // No data present
            {
                Console.WriteLine("Worksheet appears empty. Adding sample data for the pivot table.");

                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("Year");
                cells["C1"].PutValue("Amount");

                cells["A2"].PutValue("Fruit");
                cells["B2"].PutValue(2020);
                cells["C2"].PutValue(120);

                cells["A3"].PutValue("Fruit");
                cells["B3"].PutValue(2021);
                cells["C3"].PutValue(150);

                cells["A4"].PutValue("Vegetable");
                cells["B4"].PutValue(2020);
                cells["C4"].PutValue(80);

                cells["A5"].PutValue("Vegetable");
                cells["B5"].PutValue(2021);
                cells["C5"].PutValue(95);
            }
            else
            {
                Console.WriteLine("Existing data detected. Using current data range for the pivot table.");
            }

            // Determine the used range for the source data
            string sourceData = worksheet.Cells.MaxDisplayRange.RefersTo; // e.g., "A1:C5"
            Console.WriteLine($"Source data range for pivot table: {sourceData}");

            // ------------------------------------------------------------
            // 3. Add a new pivot table
            // ------------------------------------------------------------
            const string destinationCell = "E3";
            const string pivotName = "MyPivotTable";

            int pivotIndex = worksheet.PivotTables.Add(sourceData, destinationCell, pivotName);
            PivotTable pivotTable = worksheet.PivotTables[pivotIndex];
            Console.WriteLine($"Added new pivot table \"{pivotName}\" at {destinationCell} with source {sourceData}.");

            // ------------------------------------------------------------
            // 4. Configure the pivot table fields
            // ------------------------------------------------------------
            // Row field: Category (column 0)
            pivotTable.AddFieldToArea(PivotFieldType.Row, 0);
            // Column field: Year (column 1)
            pivotTable.AddFieldToArea(PivotFieldType.Column, 1);
            // Data field: Amount (column 2) – default aggregation is Sum
            pivotTable.AddFieldToArea(PivotFieldType.Data, 2);

            // Optional: set a custom name for the data field
            pivotTable.DataFields[0].Name = "Total Amount";

            // Refresh and calculate the pivot table data
            pivotTable.RefreshData();
            pivotTable.CalculateData();
            Console.WriteLine("Pivot table fields configured and data refreshed.");

            // ------------------------------------------------------------
            // 5. Save the modified workbook
            // ------------------------------------------------------------
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while processing the workbook:");
            Console.WriteLine(ex.Message);
        }
    }
}
