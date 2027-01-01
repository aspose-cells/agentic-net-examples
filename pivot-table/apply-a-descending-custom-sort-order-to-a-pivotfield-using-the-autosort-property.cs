// Title: How to sort a PivotTable row field in descending order using AutoSort in Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set descending sort on pivot row field using AutoSort | C# pivot table custom sort by data field with Aspose.Cells | Enable IsAutoSort and set IsAscendSort false for a PivotField in Aspose.Cells | Sort pivot table rows by Sales column descending in .NET | Example of descending AutoSort on a PivotField in Aspose.Cells
// Tags: Aspose.Cells pivot table descending sort | AutoSort property configuration C# | PivotField IsAutoSort usage | descending pivot row field sort .NET | custom pivot sort by data field Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace AsposeCellsPivotCustomSort
{
    // The sample creates a workbook, fills it with Category and Sales data, adds a pivot table, places 'Category' as a row field and 'Sales' as a data field, then enables automatic sorting on the row field, sets the sort direction to descending, specifies sorting by the first data field via AutoSortField, refreshes and calculates the pivot, applies a style, and saves the file as PivotFieldCustomSortDesc.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Populate sample data
                // Header row
                cells["A1"].Value = "Category";
                cells["B1"].Value = "Sales";

                // Data rows
                cells["A2"].Value = "Electronics";
                cells["B2"].Value = 1500;

                cells["A3"].Value = "Furniture";
                cells["B3"].Value = 800;

                cells["A4"].Value = "Office Supplies";
                cells["B4"].Value = 1200;

                cells["A5"].Value = "Electronics";
                cells["B5"].Value = 2000;

                cells["A6"].Value = "Furniture";
                cells["B6"].Value = 950;

                cells["A7"].Value = "Office Supplies";
                cells["B7"].Value = 400;

                // Add a pivot table based on the data range A1:B7
                // Destination top‑left cell for the pivot table is D3
                int pivotIndex = sheet.PivotTables.Add("=Sheet1!A1:B7", "D3", "SalesPivot");
                PivotTable pivotTable = sheet.PivotTables[pivotIndex];

                // Add fields: Category as row field, Sales as data field
                pivotTable.AddFieldToArea(PivotFieldType.Row, "Category");
                pivotTable.AddFieldToArea(PivotFieldType.Data, "Sales");

                // Access the row field (Category) to configure sorting
                PivotField categoryField = pivotTable.RowFields["Category"];

                // Enable automatic sorting
                categoryField.IsAutoSort = true;

                // Set descending order (IsAscendSort = false)
                categoryField.IsAscendSort = false;

                // Sort by the first data field (Sales). 
                // AutoSortField = 0 means sort by the first data field in the pivot table.
                categoryField.AutoSortField = 0;

                // Refresh the pivot table data and recalculate
                pivotTable.RefreshData();
                pivotTable.CalculateData();

                // Optional: Apply a style to make the result clearer
                pivotTable.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;

                // Save the workbook
                string outputPath = "PivotFieldCustomSortDesc.xlsx";
                workbook.Save(outputPath);

                Console.WriteLine($"Pivot table created and saved to '{outputPath}'.");
                Console.WriteLine("The 'Category' field is sorted in descending order based on 'Sales'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the pivot table:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
