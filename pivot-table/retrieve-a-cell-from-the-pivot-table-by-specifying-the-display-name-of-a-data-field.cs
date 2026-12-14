// Title: How to retrieve a pivot table cell by its custom data field display name using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# get pivot table cell using data field display name | Retrieve pivot table cell by custom field name in .NET workbook | C# example GetCellByDisplayName method for Aspose.Cells pivot tables | Find cell of renamed data field in Aspose.Cells pivot table | How to access pivot table value after changing data field display name with Aspose.Cells
// Tags: Aspose.Cells GetCellByDisplayName API | pivot table data field display name retrieval | C# Aspose.Cells pivot table cell access | custom data field name in Aspose.Cells pivot | Aspose.Cells pivot table refresh and calculate

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace RetrievePivotCellByDisplayName
{
    // The sample creates a workbook, fills it with sales data, adds a pivot table, renames the data field's display name, refreshes and calculates the pivot, then uses GetCellByDisplayName to locate the cell associated with the custom display name, prints its address, row, column, and value, and saves the workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet.
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // 2. Populate sample data for the pivot table.
                // Header row
                cells["A1"].PutValue("Product");
                cells["B1"].PutValue("Region");
                cells["C1"].PutValue("Sales");

                // Data rows
                string[,] data = new string[,]
                {
                    { "Apple",  "North", "1200" },
                    { "Apple",  "South", "850"  },
                    { "Orange", "North", "950"  },
                    { "Orange", "South", "1100" },
                    { "Banana", "North", "600"  },
                    { "Banana", "South", "750"  }
                };

                for (int i = 0; i < data.GetLength(0); i++)
                {
                    cells[i + 2, 0].PutValue(data[i, 0]); // Product
                    cells[i + 2, 1].PutValue(data[i, 1]); // Region
                    cells[i + 2, 2].PutValue(Convert.ToDouble(data[i, 2])); // Sales
                }

                // 3. Add a pivot table based on the data range.
                // Data range: A1:C7 (including header)
                // Destination top-left cell for the pivot table: E3
                int pivotIndex = sheet.PivotTables.Add("=Sheet1!A1:C7", "E3", "SalesPivot");
                PivotTable pivotTable = sheet.PivotTables[pivotIndex];

                // 4. Configure the pivot table fields.
                // Row field: Product
                pivotTable.AddFieldToArea(PivotFieldType.Row, "Product");
                // Column field: Region
                pivotTable.AddFieldToArea(PivotFieldType.Column, "Region");
                // Data field: Sales (default aggregation is Sum)
                pivotTable.AddFieldToArea(PivotFieldType.Data, "Sales");

                // 5. Change the display name of the data field to a custom value.
                // This is the name we will later use to retrieve the cell.
                string customDisplayName = "Total Sales";
                pivotTable.DataFields[0].DisplayName = customDisplayName;

                // 6. Refresh and calculate the pivot table so that it contains data.
                pivotTable.RefreshData();
                pivotTable.CalculateData();

                // 7. Retrieve the cell that corresponds to the data field using its display name.
                Cell targetCell = pivotTable.GetCellByDisplayName(customDisplayName);

                // 8. Output information about the retrieved cell.
                if (targetCell != null)
                {
                    Console.WriteLine($"Cell found for display name \"{customDisplayName}\":");
                    Console.WriteLine($"  Address : {targetCell.Name}");
                    Console.WriteLine($"  Row     : {targetCell.Row}");
                    Console.WriteLine($"  Column  : {targetCell.Column}");
                    Console.WriteLine($"  Value   : {targetCell.Value}");
                }
                else
                {
                    Console.WriteLine($"No cell was found for display name \"{customDisplayName}\".");
                }

                // 9. Save the workbook to verify the result manually if needed.
                string outputPath = "RetrievePivotCellByDisplayName_Output.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Any unexpected errors are printed to the console.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
