// Title: How to apply an ascending custom sort to a PivotTable row field using AutoSort in Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set ascending custom sort on pivot row field | Enable AutoSort for SubCategory field in an Aspose.Cells pivot table | Sort pivot table rows by Sales data field using IsAutoSort and IsAscendSort in .NET | C# example of using AutoSortField to sort pivot rows by a data column in Aspose.Cells | How to configure automatic ascending sort for a PivotField in Aspose.Cells
// Tags: Aspose.Cells pivot table custom sort | AutoSort property Aspose.Cells C# | IsAutoSort Ascending sort pivot field | PivotField AutoSortField by data column | C# Aspose.Cells sort pivot rows by data field

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

// The sample creates a workbook with Category, SubCategory, and Sales data, adds a PivotTable, places Category and SubCategory as row fields and Sales as a data field, then enables automatic sorting on the SubCategory row field, sets the sort direction to ascending, and configures the field to sort by the Sales data column using the AutoSort properties. After refreshing and calculating the pivot data, the workbook is saved as PivotCustomSortDemo.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Create a new workbook and populate it with sample data
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Header row
            cells["A1"].PutValue("Category");
            cells["B1"].PutValue("SubCategory");
            cells["C1"].PutValue("Sales");

            // Sample data rows
            string[,] sampleData = new string[,]
            {
                { "Fruit",     "Apple",    "120" },
                { "Fruit",     "Banana",   "80"  },
                { "Vegetable", "Carrot",   "150" },
                { "Vegetable", "Broccoli", "90"  },
                { "Fruit",     "Orange",   "110" },
                { "Vegetable", "Spinach",  "70"  }
            };

            for (int r = 0; r < sampleData.GetLength(0); r++)
            {
                for (int c = 0; c < sampleData.GetLength(1); c++)
                {
                    cells[r + 1, c].PutValue(sampleData[r, c]);
                }
            }

            // -----------------------------------------------------------------
            // 2. Add a PivotTable based on the data range
            // -----------------------------------------------------------------
            // Data range: A1:C7 (including header)
            int pivotIndex = sheet.PivotTables.Add("A1:C7", "E3", "SalesPivot");
            PivotTable pivotTable = sheet.PivotTables[pivotIndex];

            // Add fields to the PivotTable
            pivotTable.AddFieldToArea(PivotFieldType.Row, "Category");
            pivotTable.AddFieldToArea(PivotFieldType.Row, "SubCategory");
            pivotTable.AddFieldToArea(PivotFieldType.Data, "Sales");

            // -----------------------------------------------------------------
            // 3. Apply an ascending custom sort order to the SubCategory field
            // -----------------------------------------------------------------
            // Retrieve the SubCategory row field
            PivotField subCategoryField = pivotTable.RowFields["SubCategory"];

            // Enable automatic sorting
            subCategoryField.IsAutoSort = true;

            // Set the sort direction to ascending
            subCategoryField.IsAscendSort = true;

            // Define which field to sort by:
            //   -1  => sort by the field itself (alphabetical order)
            //   >=0 => index of a data field (0 = first data field added)
            // Here we want to sort SubCategory by the Sales values (first data field)
            subCategoryField.AutoSortField = 0; // Sort by the "Sales" data field

            // -----------------------------------------------------------------
            // 4. Refresh the PivotTable and calculate its data
            // -----------------------------------------------------------------
            pivotTable.RefreshData();
            pivotTable.CalculateData();

            // -----------------------------------------------------------------
            // 5. Save the workbook
            // -----------------------------------------------------------------
            string outputPath = "PivotCustomSortDemo.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook successfully saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while creating the pivot table with custom sort:");
            Console.WriteLine(ex.Message);
        }
    }
}
