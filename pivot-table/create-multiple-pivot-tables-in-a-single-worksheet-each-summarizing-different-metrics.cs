// Title: Create three pivot tables with sum, average, and count aggregations in one worksheet using Aspose.Cells for .NET (C#)
// Common Searches: how to create three pivot tables with different aggregation functions in a single sheet using Aspose.Cells C# | Aspose.Cells C# example for sum of sales pivot table with rows and columns | generate an average quantity pivot table with Aspose.Cells .NET | count records per year using a pivot table in Aspose.Cells C# | apply different styles to multiple pivot tables on the same worksheet with Aspose.Cells
// Tags: sum sales pivot Aspose.Cells | average quantity pivot Aspose.Cells | count records pivot Aspose.Cells | pivot table style customization Aspose.Cells | refresh pivot cache Aspose.Cells | save workbook as xlsx Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

// The C# program builds a workbook, populates sample Category, Year, Sales, Quantity, and Profit data, defines a source range, and adds three pivot tables to the same worksheet: a sum of Sales by Category and Year, an average Quantity by Category, and a count of records per Year. Each pivot uses a distinct style, the caches are refreshed, data is calculated, and the workbook is saved as MultiplePivotTables.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            using (Workbook workbook = new Workbook())
            {
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Populate sample data
                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("Year");
                cells["C1"].PutValue("Sales");
                cells["D1"].PutValue("Quantity");
                cells["E1"].PutValue("Profit");

                string[] categories = { "Fruit", "Vegetable", "Beverage" };
                Random rnd = new Random();
                int currentRow = 2; // Data starts from row 2 (1‑based)

                for (int i = 0; i < 30; i++)
                {
                    cells[currentRow, 0].PutValue(categories[rnd.Next(categories.Length)]); // Category
                    cells[currentRow, 1].PutValue(2020 + rnd.Next(3));                     // Year (2020‑2022)
                    cells[currentRow, 2].PutValue(rnd.Next(100, 1000));                    // Sales
                    cells[currentRow, 3].PutValue(rnd.Next(1, 20));                        // Quantity
                    cells[currentRow, 4].PutValue(rnd.Next(-200, 500));                    // Profit
                    currentRow++;
                }

                // Define the source data range for the pivot tables
                string sourceRange = "=Sheet1!$A$1:$E$31";

                // Access the pivot table collection of the worksheet
                PivotTableCollection pivots = sheet.PivotTables;

                // Options for creating classic‑style pivot tables
                PivotTableCreateOptions options = new PivotTableCreateOptions();

                // -------------------------------------------------
                // Pivot Table 1: Sum of Sales by Category (rows) and Year (columns)
                // -------------------------------------------------
                PivotTable pivot1 = pivots.Add(sourceRange, 4, 6, options); // G5 (row 5, column G)
                pivot1.AddFieldToArea(PivotFieldType.Row, "Category");
                pivot1.AddFieldToArea(PivotFieldType.Column, "Year");
                pivot1.AddFieldToArea(PivotFieldType.Data, "Sales");
                pivot1.DataFields[0].Function = ConsolidationFunction.Sum;
                pivot1.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;

                // -------------------------------------------------
                // Pivot Table 2: Average Quantity by Category
                // -------------------------------------------------
                PivotTable pivot2 = pivots.Add(sourceRange, 19, 6, options); // G20 (row 20, column G)
                pivot2.AddFieldToArea(PivotFieldType.Row, "Category");
                pivot2.AddFieldToArea(PivotFieldType.Data, "Quantity");
                pivot2.DataFields[0].Function = ConsolidationFunction.Average;
                pivot2.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium12;

                // -------------------------------------------------
                // Pivot Table 3: Count of records by Year
                // -------------------------------------------------
                PivotTable pivot3 = pivots.Add(sourceRange, 4, 12, options); // M5 (row 5, column M)
                pivot3.AddFieldToArea(PivotFieldType.Row, "Year");
                // Use any field as the data field; we will count the number of rows per year
                pivot3.AddFieldToArea(PivotFieldType.Data, "Category");
                pivot3.DataFields[0].Function = ConsolidationFunction.Count;
                pivot3.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium4;

                // Refresh and calculate data for all pivot tables
                foreach (PivotTable pt in pivots)
                {
                    pt.PivotCache.Refresh();   // Refresh the underlying cache
                    pt.CalculateData();        // Recalculate pivot data
                }

                // Save the workbook
                string outputPath = "MultiplePivotTables.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook successfully saved to '{outputPath}'.");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
