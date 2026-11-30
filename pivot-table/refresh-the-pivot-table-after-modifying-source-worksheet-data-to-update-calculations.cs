// Title: How to Refresh an Aspose.Cells Pivot Table in C# After Changing Source Worksheet Data
// Common Searches: Aspose.Cells C# refresh pivot table after updating source cells | C# program to recalculate pivot table using PivotTableCalculateOption | Update Excel pivot table calculations with Aspose.Cells after modifying data | Refresh pivot table data in .NET workbook when source range changes | Aspose.Cells example for refreshing pivot table after editing worksheet
// Tags: Aspose.Cells PivotTableCalculateOption RefreshData | C# refresh Excel pivot table using Aspose.Cells | recalculate pivot table after source data modification .NET | Aspose.Cells update pivot calculations programmatically | Excel pivot table refresh with Aspose.Cells API

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace RefreshPivotTableDemo
{
    // The sample loads an existing workbook or creates one with sample data, adds a pivot table on a separate sheet, modifies a source cell (C2) by increasing its value, then refreshes the pivot table by calling PivotTable.CalculateData with a PivotTableCalculateOption that has RefreshData set to true, reads a sample pivot cell value, and saves the updated workbook as output.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            const string inputPath = "input.xlsx";
            const string outputPath = "output.xlsx";

            Workbook workbook = null;
            Worksheet dataSheet = null;
            Worksheet pivotSheet = null;
            PivotTable pivotTable = null;

            try
            {
                // Load existing workbook if it exists, otherwise create a new one with sample data.
                if (File.Exists(inputPath))
                {
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a sample workbook.");
                    workbook = new Workbook();
                    dataSheet = workbook.Worksheets[0];
                    dataSheet.Name = "Data";

                    // Populate sample data
                    Cells cells = dataSheet.Cells;
                    cells["A1"].PutValue("Product");
                    cells["B1"].PutValue("Year");
                    cells["C1"].PutValue("Sales");

                    string[] products = { "Apple", "Apple", "Banana", "Banana", "Cherry", "Cherry" };
                    int[] years = { 2020, 2021, 2020, 2021, 2020, 2021 };
                    double[] sales = { 1200, 1500, 800, 950, 500, 650 };

                    for (int i = 0; i < products.Length; i++)
                    {
                        cells[i + 2, 0].PutValue(products[i]);   // Column A
                        cells[i + 2, 1].PutValue(years[i]);    // Column B
                        cells[i + 2, 2].PutValue(sales[i]);    // Column C
                    }

                    // Add a separate sheet for the pivot table
                    pivotSheet = workbook.Worksheets.Add("Pivot");

                    // Define the source range for the pivot table
                    string sourceRange = $"=Data!A1:C{products.Length + 1}";

                    // Use the older overload (still valid) to add a pivot table.
                    // Destination cell "E3" (row 3, column 5) will hold the top‑left corner of the pivot.
                    int pivotIndex = pivotSheet.PivotTables.Add(sourceRange, "E3", "PivotTable1");
                    pivotTable = pivotSheet.PivotTables[pivotIndex];

                    // Configure pivot fields
                    pivotTable.AddFieldToArea(PivotFieldType.Row, "Product");
                    pivotTable.AddFieldToArea(PivotFieldType.Column, "Year");
                    pivotTable.AddFieldToArea(PivotFieldType.Data, "Sales");

                    // Optional: set a style
                    pivotTable.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;

                    // Save the sample workbook so the user can see the starting point
                    workbook.Save(inputPath);
                    Console.WriteLine($"Sample workbook saved as \"{inputPath}\".");
                }

                // Ensure we have references to the needed sheets
                if (dataSheet == null)
                {
                    dataSheet = workbook.Worksheets["Data"] ?? workbook.Worksheets[0];
                }

                if (pivotSheet == null)
                {
                    // Try to locate a sheet that contains a pivot table
                    foreach (Worksheet ws in workbook.Worksheets)
                    {
                        if (ws.PivotTables.Count > 0)
                        {
                            pivotSheet = ws;
                            break;
                        }
                    }

                    if (pivotSheet == null)
                        throw new InvalidOperationException("No worksheet with a pivot table was found.");
                }

                // Get the first pivot table on the pivot sheet
                if (pivotTable == null)
                {
                    if (pivotSheet.PivotTables.Count == 0)
                        throw new InvalidOperationException("Pivot table collection is empty.");
                    pivotTable = pivotSheet.PivotTables[0];
                }

                Console.WriteLine($"Pivot table \"{pivotTable.Name}\" located on sheet \"{pivotSheet.Name}\".");

                // -------------------------------------------------
                // Modify source data to demonstrate refresh behavior
                // -------------------------------------------------
                Cells sourceCells = dataSheet.Cells;
                // Example: increase the sales of the first data row by 10%
                Cell targetCell = sourceCells["C2"]; // First sales value
                double originalValue = targetCell.DoubleValue;
                double newValue = originalValue * 1.10;
                targetCell.PutValue(newValue);
                Console.WriteLine($"Modified source data: Cell C2 changed from {originalValue} to {newValue}.");

                // -------------------------------------------------
                // Refresh and recalculate the pivot table
                // -------------------------------------------------
                var calcOptions = new PivotTableCalculateOption { RefreshData = true };
                pivotTable.CalculateData(calcOptions);
                Console.WriteLine("Pivot table refreshed using PivotTableCalculateOption.");

                // -------------------------------------------------
                // Output a sample value from the refreshed pivot table
                // -------------------------------------------------
                string[] sampleAddresses = { "F4", "G4", "F5", "G5" };
                foreach (string addr in sampleAddresses)
                {
                    Cell c = pivotSheet.Cells[addr];
                    if (c != null && c.Type != CellValueType.IsNull)
                    {
                        Console.WriteLine($"Pivot cell {addr} value: {c.StringValue}");
                        break;
                    }
                }

                // -------------------------------------------------
                // Save the updated workbook
                // -------------------------------------------------
                workbook.Save(outputPath);
                Console.WriteLine($"Updated workbook saved as \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
