// Title: How to apply a numeric greater‑than filter to a worksheet column with Aspose.Cells AutoFilter in C#
// Common Searches: Aspose.Cells C# filter rows where column value is greater than a specific number | C# apply AutoFilter to show only sales above 150 using Aspose.Cells | Using Aspose.Cells to set a value filter on an Excel column in .NET | How to programmatically filter Excel data by numeric threshold with Aspose.Cells | Aspose.Cells AutoFilter example for numeric greater‑than condition in C#
// Tags: Aspose.Cells AutoFilter numeric greater‑than filter | C# apply value filter to Excel column | Aspose.Cells filter rows by sales amount | Excel AutoFilter using Aspose.Cells .NET | Save filtered workbook as XLSX with Aspose.Cells

using System;
using Aspose.Cells;

// The example creates a workbook, fills it with item and sales data, defines an AutoFilter range covering the header and data rows, applies a numeric greater‑than filter on the Sales column (column index 1) to display only rows where sales exceed 150, refreshes the filter, and saves the filtered result as FilteredSalesData.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Threshold for sales filter
            double salesThreshold = 150.0;

            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "SalesData";

            // Populate header
            sheet.Cells["A1"].PutValue("Item");
            sheet.Cells["B1"].PutValue("Sales");

            // Sample data
            string[] items = { "Laptop", "Tablet", "Smartphone", "Monitor", "Keyboard", "Mouse" };
            double[] sales = { 1200.0, 300.0, 850.0, 200.0, 75.0, 45.0 };

            for (int i = 0; i < items.Length; i++)
            {
                sheet.Cells[i + 2, 0].PutValue(items[i]);   // Column A (0‑based)
                sheet.Cells[i + 2, 1].PutValue(sales[i]); // Column B (1‑based)
            }

            // Define the range that will have the auto‑filter (including header)
            sheet.AutoFilter.Range = "A1:B7";

            // Apply a value filter on the Sales column (column index 1) to show only rows where Sales > threshold
            sheet.AutoFilter.Filter(1, ">" + salesThreshold);
            sheet.AutoFilter.Refresh(); // Refresh to apply the filter

            // Save the workbook
            string outputPath = "FilteredSalesData.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook saved to '{outputPath}'.");
            Console.WriteLine($"Applied value filter: Sales > {salesThreshold}");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
