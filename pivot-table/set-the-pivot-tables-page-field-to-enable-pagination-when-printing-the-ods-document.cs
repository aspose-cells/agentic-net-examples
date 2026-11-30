// Title: Add a page field to a pivot table for ODS print pagination using Aspose.Cells for .NET (C#)
// Common Searches: how to add a page field to a pivot table in Aspose.Cells C# for ODS printing | Aspose.Cells C# example for printing each region on a separate ODS page using a pivot table | enable pagination of ODS documents with pivot table page fields in Aspose.Cells | configure Aspose.Cells to allow multiple filters per field for ODS pivot table pagination | save a workbook with a pivot table page field as an ODS file using Aspose.Cells C#
// Tags: pivot table page field ODS | Aspose.Cells ODS pagination | set page field C# | multiple filters per field option | save workbook as ODS

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace AsposeCellsPivotOdsPagination
{
    // The sample creates a workbook, populates sample data, adds a pivot table, assigns the Region field as a page field to generate separate pages per region when printing the ODS file, enables multiple filters per field, sets the page field to show all items, refreshes and calculates the pivot, and saves the result as an ODS document using Aspose.Cells for .NET.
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

                // ------------------------------------------------------------
                // Populate sample data for the pivot table
                // ------------------------------------------------------------
                // Header row
                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("Region");
                cells["C1"].PutValue("Sales");

                // Data rows
                string[] categories = { "Electronics", "Electronics", "Furniture", "Furniture", "Office Supplies", "Office Supplies" };
                string[] regions = { "North", "South", "North", "South", "North", "South" };
                double[] sales = { 1200, 1500, 800, 950, 400, 600 };

                for (int i = 0; i < categories.Length; i++)
                {
                    cells[i + 1, 0].PutValue(categories[i]);   // Column A
                    cells[i + 1, 1].PutValue(regions[i]);    // Column B
                    cells[i + 1, 2].PutValue(sales[i]);      // Column C
                }

                // ------------------------------------------------------------
                // Create a pivot table based on the data range
                // ------------------------------------------------------------
                // Define the source data range (including headers)
                string sourceData = "=Sheet1!A1:C7";

                // Destination top‑left cell for the pivot table
                string destination = "E3";

                // Add the pivot table to the worksheet
                int pivotIndex = sheet.PivotTables.Add(sourceData, destination, "SalesPivot");
                PivotTable pivot = sheet.PivotTables[pivotIndex];

                // ------------------------------------------------------------
                // Add fields to the pivot table
                // ------------------------------------------------------------
                // Row field – Category
                pivot.AddFieldToArea(PivotFieldType.Row, "Category");

                // Column field – Region
                pivot.AddFieldToArea(PivotFieldType.Column, "Region");

                // Data field – Sales (sum)
                pivot.AddFieldToArea(PivotFieldType.Data, "Sales");

                // ------------------------------------------------------------
                // Add a page field to enable pagination when printing ODS
                // ------------------------------------------------------------
                // The page field will be the Region field – each region will be printed on a separate page
                pivot.AddFieldToArea(PivotFieldType.Page, "Region");

                // Enable multiple filters per field (helps with pagination in ODS)
                pivot.AllowMultipleFiltersPerField = true;

                // Optionally, set the page field to show all items (so all pages are generated)
                if (pivot.PageFields.Count > 0)
                {
                    // -1 means "All Items" – this ensures every page is printed
                    pivot.PageFields[0].CurrentPageItem = -1;
                }

                // Refresh and calculate the pivot table data
                pivot.RefreshData();
                pivot.CalculateData();

                // ------------------------------------------------------------
                // Save the workbook as an ODS file
                // ------------------------------------------------------------
                string outputPath = "PivotTableWithPageField.ods";
                workbook.Save(outputPath, SaveFormat.Ods);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("The pivot table contains a page field which enables pagination when the ODS document is printed.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}
