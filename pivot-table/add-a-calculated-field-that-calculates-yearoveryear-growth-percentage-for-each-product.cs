// Title: Add a Year‑over‑Year growth calculated field to an Aspose.Cells pivot table using C#
// Common Searches: how to add a calculated field for YoY growth in an Aspose.Cells pivot table using C# | Aspose.Cells C# example for year over year percentage calculation in pivot tables | C# code to format a pivot table calculated field as a percentage with Aspose.Cells | refresh pivot cache after adding a calculated field in Aspose.Cells for .NET | create a pivot table from a dynamic data range and add YoY growth field using Aspose.Cells
// Tags: Aspose.Cells calculated field growth | pivot table percentage number format C# | pivot cache refresh Aspose.Cells | dynamic source range for pivot Aspose.Cells | C# create pivot table from workbook

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;

// The example checks for a source workbook, creates sample product‑year‑sales data if missing, loads the workbook, defines a dynamic data range, adds a new worksheet, creates a pivot table with Product rows, Year columns, and Sales values, then adds a calculated field named YoYGrowth using the formula ('Sales' - PrevYearSales) / PrevYearSales, formats this field as a percentage with two decimal places, refreshes the pivot cache, recalculates the pivot data, and saves the result to a new XLSX file.
class Program
{
    static void Main()
    {
        try
        {
            // Path to the source data workbook
            string dataPath = "data.xlsx";

            // Ensure the source workbook exists; if not, create sample data
            if (!File.Exists(dataPath))
            {
                CreateSampleDataWorkbook(dataPath);
                Console.WriteLine($"Sample data workbook created at '{dataPath}'.");
            }

            // Load the workbook containing product, year, and sales data
            Workbook workbook = new Workbook(dataPath);
            Worksheet dataSheet = workbook.Worksheets[0];
            Cells cells = dataSheet.Cells;

            // Define the source range for the pivot table (including headers)
            int lastRow = cells.MaxDataRow + 1; // MaxDataRow is zero‑based
            string sourceRange = $"A1:C{lastRow}";

            // Add a new worksheet to host the pivot table
            Worksheet pivotSheet = workbook.Worksheets.Add("Pivot");

            // Destination cell for the pivot table (A3 => row 2, column 0, zero‑based)
            int destRow = 2;
            int destColumn = 0;

            // Create the pivot table using the recommended overload
            PivotTableCreateOptions options = new PivotTableCreateOptions
            {
                IsXlsClassic = true // preserve classic behavior
            };
            PivotTable pivotTable = pivotSheet.PivotTables.Add(sourceRange, destRow, destColumn, options);

            // Add fields to the pivot table
            pivotTable.AddFieldToArea(PivotFieldType.Row, "Product");
            pivotTable.AddFieldToArea(PivotFieldType.Column, "Year");
            pivotTable.AddFieldToArea(PivotFieldType.Data, "Sales");

            // Add a calculated field for Year‑over‑Year growth percentage
            string calcFieldName = "YoYGrowth";
            string calcFormula = "=('Sales' - PrevYearSales) / PrevYearSales";
            pivotTable.AddCalculatedField(calcFieldName, calcFormula);

            // Format the calculated field as a percentage with two decimal places
            PivotField growthField = pivotTable.DataFields[calcFieldName];
            growthField.NumberFormat = "0.00%";

            // Refresh the pivot cache and calculate the pivot data
            pivotTable.PivotCache.Refresh();
            pivotTable.CalculateData();

            // Save the workbook with the new pivot table
            string outputPath = "PivotYoYGrowth.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Pivot table with YoY growth saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }

    /// <param name="path">File path where the workbook will be saved.</param>
    private static void CreateSampleDataWorkbook(string path)
    {
        try
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            Cells c = ws.Cells;

            // Headers
            c["A1"].PutValue("Product");
            c["B1"].PutValue("Year");
            c["C1"].PutValue("Sales");

            // Sample data for two years (2020 and 2021) and three products
            string[] products = { "Apple", "Banana", "Cherry" };
            int[] years = { 2020, 2021 };
            Random rnd = new Random();

            int row = 1; // zero‑based index; row 1 corresponds to Excel row 2
            foreach (int year in years)
            {
                foreach (string product in products)
                {
                    c[row, 0].PutValue(product);
                    c[row, 1].PutValue(year);
                    c[row, 2].PutValue(rnd.Next(1000, 5001));
                    row++;
                }
            }

            wb.Save(path, SaveFormat.Xlsx);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to create sample data workbook: {ex.Message}");
        }
    }
}
