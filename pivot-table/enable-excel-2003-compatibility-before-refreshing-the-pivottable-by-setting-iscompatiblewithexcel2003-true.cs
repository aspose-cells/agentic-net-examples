// Title: How to enable Excel 2003 compatibility for an Aspose.Cells PivotTable before refreshing in C#
// Common Searches: Aspose.Cells C# set IsExcel2003Compatible before RefreshData | Enable Excel 2003 compatibility for pivot tables using Aspose.Cells .NET | Truncate strings longer than 255 characters in Aspose.Cells pivot cache | Refresh Aspose.Cells pivot table after setting Excel 2003 compatibility | Create Excel 2003‑compatible pivot table with Aspose.Cells in C#
// Tags: set IsExcel2003Compatible Aspose.Cells | pivot table compatibility mode C# | truncate long strings Excel2003 Aspose.Cells | refresh pivot cache after compatibility flag | Aspose.Cells Excel 2003 limits handling

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

// The example creates a workbook, adds sample data, builds a pivot table, sets the IsExcel2003Compatible flag to true before calling RefreshData and CalculateData, and saves the file, ensuring strings exceeding 255 characters are truncated to meet Excel 2003 limits.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet for data
            Workbook workbook = new Workbook();
            Worksheet dataSheet = workbook.Worksheets[0];
            dataSheet.Name = "Data";

            // Populate sample data
            dataSheet.Cells["A1"].PutValue("Product");
            dataSheet.Cells["B1"].PutValue("Description");
            dataSheet.Cells["C1"].PutValue("Status");
            dataSheet.Cells["D1"].PutValue("Date");

            dataSheet.Cells["A2"].PutValue("Product1");
            dataSheet.Cells["B2"].PutValue("Short description");
            dataSheet.Cells["C2"].PutValue("Active");
            dataSheet.Cells["D2"].PutValue(DateTime.Now);

            dataSheet.Cells["A3"].PutValue("Product2");
            dataSheet.Cells["B3"].PutValue("Very long description that exceeds Excel 2003 limits when used in pivot tables");
            dataSheet.Cells["C3"].PutValue("Inactive");
            dataSheet.Cells["D3"].PutValue(DateTime.Now.AddDays(-1));

            // Add a new worksheet that will host the pivot table
            Worksheet pivotSheet = workbook.Worksheets.Add("PivotTable");

            // Add a pivot table: source range A1:D3, destination start cell A4
            // The last parameter (false) indicates that the pivot table will not be created as a data source for another pivot table
            int pivotIndex = pivotSheet.PivotTables.Add("PivotTable", "A1:D3", "A4", false);
            PivotTable pivotTable = pivotSheet.PivotTables[pivotIndex];

            // Configure the pivot fields
            // Row field: Product (column index 0)
            // Data field: Description (column index 1)
            pivotTable.AddFieldToArea(PivotFieldType.Row, 0);
            pivotTable.AddFieldToArea(PivotFieldType.Data, 1);

            // Enable Excel 2003 compatibility BEFORE refreshing the pivot table
            // This ensures that any string longer than 255 characters will be truncated according to Excel 2003 limits
            pivotTable.IsExcel2003Compatible = true;

            // Refresh the pivot cache and calculate the pivot data
            pivotTable.RefreshData();
            pivotTable.CalculateData();

            // Save the workbook to disk
            string outputPath = "PivotTableExcel2003Compatibility.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            // Report any errors that occur during processing
            Console.Error.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
