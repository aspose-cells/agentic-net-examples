// Title: Enable pagination for a PivotTable page field when printing an ODS workbook with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# enable pagination for pivot table page field in ODS output | How to print each page field item on a separate page using Aspose.Cells .NET | Set CurrentPageItem to -1 for all page items in a pivot table with Aspose.Cells | Allow multiple filters per field for pivot table printing in an ODS file using C#
// Tags: pivot table pagination Aspose.Cells | set currentpageitem -1 Aspose.Cells | allow multiple filters per field Aspose.Cells | save workbook as ODS Aspose.Cells | configure pivot page field for printing

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotTablePageFieldOdsDemo
{
    // Creates a workbook, adds sample data, builds a PivotTable with row, column, data and page fields, sets the page field's CurrentPageItem to -1 and enables AllowMultipleFiltersPerField to generate a separate printed page for each filter, refreshes the cache, calculates data, and saves the result as an ODS file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // -----------------------------------------------------------------
                // 2. Populate sample data that will be used as the pivot cache source
                // -----------------------------------------------------------------
                // Header row
                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("Region");
                cells["C1"].PutValue("Sales");

                // Data rows
                string[] categories = { "Electronics", "Electronics", "Furniture", "Furniture", "Office Supplies", "Office Supplies" };
                string[] regions    = { "North", "South", "North", "South", "North", "South" };
                double[] sales      = { 1200, 1500, 800, 950, 400, 620 };

                for (int i = 0; i < categories.Length; i++)
                {
                    cells[i + 1, 0].PutValue(categories[i]); // Column A
                    cells[i + 1, 1].PutValue(regions[i]);   // Column B
                    cells[i + 1, 2].PutValue(sales[i]);     // Column C
                }

                // -----------------------------------------------------------------
                // 3. Add a PivotTable to the worksheet
                // -----------------------------------------------------------------
                // Define the source data range (including header)
                string sourceData = "=Sheet1!A1:C7";

                // Destination top‑left cell for the pivot table (E3)
                int destRow = 2;   // zero‑based row index for row 3
                int destCol = 4;   // zero‑based column index for column E

                // Use the non‑obsolete overload that returns a PivotTable object
                PivotTableCreateOptions options = new PivotTableCreateOptions();
                PivotTable pivot = sheet.PivotTables.Add(sourceData, destRow, destCol, options);
                pivot.Name = "SalesPivot";

                // -----------------------------------------------------------------
                // 4. Configure the pivot fields
                // -----------------------------------------------------------------
                // Row field – Category
                pivot.AddFieldToArea(PivotFieldType.Row, "Category");

                // Column field – Region
                pivot.AddFieldToArea(PivotFieldType.Column, "Region");

                // Data field – Sales (sum)
                pivot.AddFieldToArea(PivotFieldType.Data, "Sales");

                // Page field – Region (report filter)
                pivot.AddFieldToArea(PivotFieldType.Page, "Region");

                // -----------------------------------------------------------------
                // 5. Enable pagination for printing
                // -----------------------------------------------------------------
                // When a pivot table contains a page field, each page item is printed on a separate page.
                // Ensure the page field is not filtered (show all items) so that all pages are generated.
                if (pivot.PageFields.Count > 0)
                {
                    // -1 means "All items" (no filter) – this forces pagination for every page item.
                    pivot.PageFields[0].CurrentPageItem = -1;

                    // Enable multiple page items to be printed on separate pages.
                    pivot.AllowMultipleFiltersPerField = true;
                }

                // Refresh the pivot cache and calculate the pivot data after making changes
                pivot.PivotCache.Refresh();
                pivot.CalculateData();

                // -----------------------------------------------------------------
                // 6. Save the workbook as an ODS file
                // -----------------------------------------------------------------
                string outputPath = "PivotTableWithPageField.ods";

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath, SaveFormat.Ods);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("The pivot table contains a page field, which enables pagination when printing the ODS document.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}
