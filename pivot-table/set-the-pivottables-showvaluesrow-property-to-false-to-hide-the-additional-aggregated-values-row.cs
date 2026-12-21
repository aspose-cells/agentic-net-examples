// Title: Hide the aggregated values row in an Aspose.Cells PivotTable using C#
// Common Searches: C# Aspose.Cells hide values row in pivot table | Set ShowValuesRow to false in Aspose.Cells pivot table example | Remove extra total row from Aspose.Cells pivot table using .NET | Aspose.Cells PivotTable ShowValuesRow usage in C# | How to disable the values row in a pivot table with Aspose.Cells
// Tags: Aspose.Cells ShowValuesRow property | C# pivot table configuration Aspose.Cells | extra values row suppression Aspose.Cells | Aspose.Cells generate XLSX pivot table | pivot table aggregated row removal C#

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotTableShowValuesRowDemo
{
    // The example creates a workbook, fills it with sample data, adds a PivotTable on range A1:C7, configures row, column, and data fields, sets the ShowValuesRow property to false to hide the extra aggregated values row, refreshes and calculates the pivot data, and saves the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 2. Populate sample data for the pivot table
                Cells cells = sheet.Cells;
                cells["A1"].PutValue("Fruit");
                cells["B1"].PutValue("Year");
                cells["C1"].PutValue("Amount");

                string[] fruits = { "Apple", "Banana", "Apple", "Banana", "Apple", "Banana" };
                int[] years = { 2020, 2020, 2021, 2021, 2022, 2022 };
                int[] amounts = { 50, 30, 70, 40, 90, 60 };

                for (int i = 0; i < fruits.Length; i++)
                {
                    cells[$"A{i + 2}"].PutValue(fruits[i]);
                    cells[$"B{i + 2}"].PutValue(years[i]);
                    cells[$"C{i + 2}"].PutValue(amounts[i]);
                }

                // 3. Add a pivot table based on the data range
                // Data range: A1:C7 (including header row)
                int pivotIndex = sheet.PivotTables.Add("=Sheet1!A1:C7", "E3", "FruitPivot");
                PivotTable pivot = sheet.PivotTables[pivotIndex];

                // 4. Configure the pivot table fields
                // Row field: Fruit
                // Column field: Year
                // Data field: Amount (sum)
                pivot.AddFieldToArea(PivotFieldType.Row, "Fruit");
                pivot.AddFieldToArea(PivotFieldType.Column, "Year");
                pivot.AddFieldToArea(PivotFieldType.Data, "Amount");

                // 5. Hide the additional aggregated values row
                // By default ShowValuesRow is true; set it to false to hide the row.
                pivot.ShowValuesRow = false;

                // 6. Refresh and calculate the pivot table data
                pivot.RefreshData();
                pivot.CalculateData();

                // 7. Save the workbook to a file
                string outputPath = "PivotTable_ShowValuesRow_False.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine($"ShowValuesRow property is set to: {pivot.ShowValuesRow}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the pivot table:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
