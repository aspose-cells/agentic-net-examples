// Title: Create a styled PivotTable and save the workbook as XLSX using Aspose.Cells for .NET
// Common Searches: how to add a PivotTable to a worksheet and save as XLSX with Aspose.Cells C# | Aspose.Cells C# example for creating, styling and exporting a PivotTable | default workbook save options for Excel files that contain PivotTables in Aspose.Cells | C# code to refresh and calculate PivotTable data before saving with Aspose.Cells | export a configured PivotTable to Excel using the Aspose.Cells .NET library
// Tags: Aspose.Cells create PivotTable C# | Aspose.Cells style PivotTable | Aspose.Cells save workbook as XLSX | Aspose.Cells refresh PivotTable data | Aspose.Cells default save options

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotTableSaveDemo
{
    // The sample creates a new Workbook, populates it with sample data, defines a source range, adds a PivotTable named "SalesPivot" at cell E5, configures Category as rows, Year as columns, and Amount as data, applies a medium style, renames the row field, refreshes and calculates the PivotTable, and finally saves the workbook to "ConfiguredPivotTable.xlsx" using Aspose.Cells' default XLSX save options.
    class Program
    {
        static void Main(string[] args)
        {
            // Path where the workbook will be saved
            string outputPath = "ConfiguredPivotTable.xlsx";

            try
            {
                // Create a new workbook
                using (Workbook workbook = new Workbook())
                {
                    // Access the first worksheet
                    Worksheet sheet = workbook.Worksheets[0];
                    Cells cells = sheet.Cells;

                    // Populate sample data for the pivot table
                    // Header row
                    cells["A1"].PutValue("Category");
                    cells["B1"].PutValue("Year");
                    cells["C1"].PutValue("Amount");

                    // Data rows
                    string[,] data = new string[,]
                    {
                        { "Fruit", "2020", "50" },
                        { "Fruit", "2020", "60" },
                        { "Fruit", "2020", "70" },
                        { "Fruit", "2020", "80" },
                        { "Fruit", "2021", "90" },
                        { "Fruit", "2021", "100" },
                        { "Fruit", "2021", "110" },
                        { "Fruit", "2021", "120" },

                        { "Vegetable", "2020", "30" },
                        { "Vegetable", "2020", "40" },
                        { "Vegetable", "2021", "55" },
                        { "Vegetable", "2021", "65" }
                    };

                    int startRow = 1; // zero‑based index (row 2 in Excel)
                    for (int i = 0; i < data.GetLength(0); i++)
                    {
                        cells[$"A{startRow + i + 1}"].PutValue(data[i, 0]);
                        cells[$"B{startRow + i + 1}"].PutValue(int.Parse(data[i, 1]));
                        cells[$"C{startRow + i + 1}"].PutValue(double.Parse(data[i, 2]));
                    }

                    // Define the source range for the pivot table (including headers)
                    string sourceRange = $"=Sheet1!A1:C{data.GetLength(0) + 1}";

                    // Add a pivot table to the worksheet
                    PivotTableCollection pivots = sheet.PivotTables;
                    int pivotIndex = pivots.Add(sourceRange, "E5", "SalesPivot");
                    PivotTable pivot = pivots[pivotIndex];

                    // Configure fields: Category -> Row, Year -> Column, Amount -> Data
                    pivot.AddFieldToArea(PivotFieldType.Row, "Category");
                    pivot.AddFieldToArea(PivotFieldType.Column, "Year");
                    pivot.AddFieldToArea(PivotFieldType.Data, "Amount");

                    // Optional: set a style for the pivot table
                    pivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;

                    // Optional: customize a row field (e.g., change its display name)
                    if (pivot.RowFields.Count > 0)
                    {
                        PivotField rowField = pivot.RowFields[0];
                        rowField.DisplayName = "Product Category";
                    }

                    // Refresh and calculate the pivot table data
                    pivot.RefreshData();
                    pivot.CalculateData();

                    // Save the workbook using default save options (XLSX format)
                    workbook.Save(outputPath);

                    Console.WriteLine($"Workbook with configured PivotTable saved successfully to '{outputPath}'.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating or saving the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
