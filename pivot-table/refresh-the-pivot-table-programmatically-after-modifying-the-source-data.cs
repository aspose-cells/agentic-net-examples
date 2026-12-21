// Title: How to programmatically refresh an Aspose.Cells PivotTable after updating source data in C#
// Common Searches: C# Aspose.Cells refresh pivot table after changing worksheet data | using PivotTableCalculateOption RefreshData to update pivot cache in .NET | recalculate Aspose.Cells pivot table programmatically after modifying source range | Aspose.Cells .NET example for refreshing pivot table cache | update pivot table values dynamically with Aspose.Cells C# code
// Tags: Aspose.Cells pivot table refresh C# | PivotTableCalculateOption RefreshData .NET | programmatic pivot cache update Aspose.Cells | refresh pivot table after source change C# | calculate pivot data Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

// The example creates a workbook with sample sales data, adds a PivotTable, modifies source cells, then refreshes the pivot cache using PivotTableCalculateOption with RefreshData=true, recalculates the PivotTable, reads a refreshed value, and saves the workbook as an XLSX file.
class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Create a new workbook and fill it with sample source data
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Header row
            cells["A1"].PutValue("Category");
            cells["B1"].PutValue("Region");
            cells["C1"].PutValue("Sales");

            // Sample data rows
            string[,] data = new string[,]
            {
                { "Fruit",   "North", "1200" },
                { "Fruit",   "South", "1500" },
                { "Vegetable","North","800"  },
                { "Vegetable","South","950"  },
                { "Beverage","North","2000" },
                { "Beverage","South","2300" }
            };

            for (int i = 0; i < data.GetLength(0); i++)
            {
                cells[i + 2, 0].PutValue(data[i, 0]); // Category
                cells[i + 2, 1].PutValue(data[i, 1]); // Region
                cells[i + 2, 2].PutValue(Convert.ToDouble(data[i, 2])); // Sales
            }

            // -----------------------------------------------------------------
            // 2. Add a PivotTable based on the source data
            // -----------------------------------------------------------------
            // Define the source range (including headers)
            string sourceRange = "A1:C7";

            // Destination top‑left cell for the pivot table
            string pivotDestination = "E3";

            // Add the pivot table
            int pivotIndex = sheet.PivotTables.Add(sourceRange, pivotDestination, "SalesPivot");
            PivotTable pivot = sheet.PivotTables[pivotIndex];

            // Configure fields:
            // Row field – Category
            // Column field – Region
            // Data field – Sales (sum)
            pivot.AddFieldToArea(PivotFieldType.Row, "Category");
            pivot.AddFieldToArea(PivotFieldType.Column, "Region");
            pivot.AddFieldToArea(PivotFieldType.Data, "Sales");

            // Optional: give the data field a friendly name
            pivot.DataFields[0].DisplayName = "Total Sales";

            // Initial calculation so the pivot table shows data
            pivot.CalculateData();

            // -----------------------------------------------------------------
            // 3. Modify the source data after the pivot has been created
            // -----------------------------------------------------------------
            // Change some sales figures to simulate an update
            cells["C2"].PutValue(1800); // Fruit, North
            cells["C5"].PutValue(900);  // Vegetable, North
            cells["C7"].PutValue(2500); // Beverage, South

            // -----------------------------------------------------------------
            // 4. Refresh the pivot cache and recalculate the pivot table
            // -----------------------------------------------------------------
            // Option 1 – using PivotTableCalculateOption
            PivotTableCalculateOption calcOption = new PivotTableCalculateOption
            {
                RefreshData = true   // Refreshes the cache from the modified source data
            };
            pivot.CalculateData(calcOption);

            // Option 2 – explicit calls (uncomment if you prefer this style)
            // pivot.RefreshData();
            // pivot.CalculateData();

            // -----------------------------------------------------------------
            // 5. Read a value from the refreshed pivot table to verify the update
            // -----------------------------------------------------------------
            // The pivot table starts at E3; the first data cell (row total for Fruit/North) is at F4
            string refreshedValue = cells["F4"].StringValue;
            Console.WriteLine("Refreshed pivot value (Fruit / North): " + refreshedValue);

            // -----------------------------------------------------------------
            // 6. Save the workbook so you can inspect the result manually
            // -----------------------------------------------------------------
            string outputPath = "PivotRefreshDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine("Workbook saved to: " + outputPath);
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
