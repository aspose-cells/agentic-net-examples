// Title: How to set a custom calculation error string for a PivotTable using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set custom error text for PivotTable calculation errors | DisplayErrorString property example for handling #DIV/0! in Aspose.Cells pivot tables | Replace Excel pivot error values with a custom string using Aspose.Cells .NET | Show "Calc Error" instead of #DIV/0! in a PivotTable with Aspose.Cells C# | Configure a PivotTable to display a custom error message in C# using Aspose.Cells
// Tags: Aspose.Cells PivotTable custom error string | DisplayErrorString property Aspose.Cells | PivotTable calculation error handling C# | Aspose.Cells replace #DIV/0! in pivot | C# set PivotTable error message Aspose

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

// The example creates a workbook, adds sample data that triggers a division‑by‑zero error, builds a PivotTable on the range, enables the DisplayErrorString flag, assigns a custom error string "Calc Error", refreshes and calculates the pivot data, and saves the file as PivotTableWithCustomErrorString.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // -------------------------------------------------
            // Populate sample data that will generate a calculation error
            // -------------------------------------------------
            // Header row
            cells["A1"].Value = "Product";
            cells["B1"].Value = "Quantity";
            cells["C1"].Value = "Price";
            cells["D1"].Value = "Total"; // Formula column (Quantity / Price)

            // Row 2 – normal data
            cells["A2"].Value = "Apple";
            cells["B2"].Value = 10;
            cells["C2"].Value = 5;
            cells["D2"].Formula = "=B2/C2"; // 10 / 5 = 2

            // Row 3 – will cause division by zero
            cells["A3"].Value = "Banana";
            cells["B3"].Value = 8;
            cells["C3"].Value = 0;          // Price = 0 -> division by zero
            cells["D3"].Formula = "=B3/C3"; // 8 / 0 -> #DIV/0! error

            // -------------------------------------------------
            // Create a PivotTable based on the data range A1:D3
            // -------------------------------------------------
            int pivotIndex = sheet.PivotTables.Add("A1:D3", "F5", "PivotTable1");
            PivotTable pivot = sheet.PivotTables[pivotIndex];

            // Add fields: Product as Row, Total as Data
            pivot.AddFieldToArea(PivotFieldType.Row, "Product");
            pivot.AddFieldToArea(PivotFieldType.Data, "Total");

            // -------------------------------------------------
            // Configure custom error handling
            // -------------------------------------------------
            // Show a custom string instead of the default Excel error text
            pivot.DisplayErrorString = true;
            pivot.ErrorString = "Calc Error";

            // Refresh the source data and calculate the pivot values
            pivot.RefreshData();
            pivot.CalculateData();

            // -------------------------------------------------
            // Save the workbook
            // -------------------------------------------------
            string outFile = "PivotTableWithCustomErrorString.xlsx";
            workbook.Save(outFile);
            Console.WriteLine($"Pivot table created successfully. Output file: {outFile}");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while processing the workbook:");
            Console.WriteLine(ex.Message);
        }
    }
}
