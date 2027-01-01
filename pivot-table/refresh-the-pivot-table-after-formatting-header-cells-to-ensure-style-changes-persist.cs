// Title: How to refresh an Aspose.Cells PivotTable in C# after applying a custom header style
// Common Searches: Aspose.Cells C# refresh pivot table after formatting header cells | Persist custom header style in Aspose.Cells pivot tables | C# example using RefreshData and CalculateData for styled pivot tables | Apply and keep header formatting on Aspose.Cells PivotTable | RefreshData method usage to retain pivot table styles in .NET
// Tags: Aspose.Cells pivot table header styling | RefreshData method Aspose.Cells | CalculateData after Format Aspose.Cells | C# pivot table style persistence | Aspose.Cells Xlsx pivot table refresh

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Pivot;

// The sample creates a workbook, fills it with sample data, adds a pivot table, defines a custom style for the pivot table header cells, applies the style with the Format method, then calls RefreshData and CalculateData to ensure the styling remains, and finally saves the workbook as an XLSX file.
class Program
{
    static void Main()
    {
        // Create a new workbook and get the first worksheet
        Workbook workbook = new Workbook();
        Worksheet worksheet = workbook.Worksheets[0];
        Cells cells = worksheet.Cells;

        // -------------------------------------------------
        // 1. Populate sample data for the pivot table
        // -------------------------------------------------
        cells["A1"].PutValue("Category");
        cells["B1"].PutValue("Region");
        cells["C1"].PutValue("Sales");

        string[] categories = { "Fruit", "Fruit", "Vegetable", "Vegetable", "Fruit" };
        string[] regions    = { "North", "South", "North", "South", "East" };
        double[] sales      = { 1200, 1500, 800, 950, 1100 };

        for (int i = 0; i < categories.Length; i++)
        {
            cells[i + 1, 0].PutValue(categories[i]); // Column A
            cells[i + 1, 1].PutValue(regions[i]);   // Column B
            cells[i + 1, 2].PutValue(sales[i]);     // Column C
        }

        // -------------------------------------------------
        // 2. Add a pivot table based on the data range
        // -------------------------------------------------
        // Data range: A1:C6 (including header row)
        // Destination: start at cell E3
        int pivotIndex = worksheet.PivotTables.Add("=Sheet1!A1:C6", "E3", "SalesPivot");
        PivotTable pivotTable = worksheet.PivotTables[pivotIndex];

        // Add fields to the pivot table
        pivotTable.AddFieldToArea(PivotFieldType.Row, "Category");
        pivotTable.AddFieldToArea(PivotFieldType.Column, "Region");
        pivotTable.AddFieldToArea(PivotFieldType.Data, "Sales");

        // Populate the pivot table with calculated data
        pivotTable.CalculateData();

        // -------------------------------------------------
        // 3. Create a style for the pivot table header cells
        // -------------------------------------------------
        Style headerStyle = workbook.CreateStyle();
        headerStyle.Font.Name = "Calibri";
        headerStyle.Font.Size = 12;
        headerStyle.Font.IsBold = true;
        headerStyle.ForegroundColor = Color.LightBlue;
        headerStyle.Pattern = BackgroundType.Solid;

        // -------------------------------------------------
        // 4. Apply the style to the header cells inside the pivot area
        // -------------------------------------------------
        // The Format(row, column, style) method uses zero‑based indexes
        // relative to the pivot table area (not the worksheet).
        // Header for the Row field (Category) is at (0,0)
        // Header for the Column field (Region) is at (0,1)
        pivotTable.Format(0, 0, headerStyle);
        pivotTable.Format(0, 1, headerStyle);

        // -------------------------------------------------
        // 5. Refresh the pivot table so that the style changes persist
        // -------------------------------------------------
        // RefreshData reloads the source data, and CalculateData rebuilds the view.
        pivotTable.RefreshData();
        pivotTable.CalculateData();

        // -------------------------------------------------
        // 6. Save the workbook
        // -------------------------------------------------
        string outputPath = "PivotTableRefreshDemo.xlsx";
        workbook.Save(outputPath, SaveFormat.Xlsx);
        Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
    }
}
