// Title: Apply the built‑in Accounting number format to a total sales cell with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells how to format a SUM result cell as accounting | set accounting number format for a calculated cell using Aspose.Cells | Aspose.Cells apply built‑in number format 39 to a total sales column | format Excel total row with accounting style in C# using Aspose | using Aspose.Cells .NET style to display currency with accounting format
// Tags: Aspose.Cells accounting style formatting | set built‑in number format 39 in C# | style total sales cell with accounting format | format Excel cell as accounting using Aspose.Cells | apply number format to formula result .NET

using System;
using Aspose.Cells;

// The example creates a workbook, adds product and sales data, inserts a SUM formula for total sales, calculates the formula, defines a style using the built‑in accounting number format (Number = 39), applies this style to the total cell (B4), and saves the file as an XLSX workbook.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // Populate sample sales data
            cells["A1"].PutValue("Product");
            cells["B1"].PutValue("Sales");

            cells["A2"].PutValue("Widget");
            cells["B2"].PutValue(1234.56);

            cells["A3"].PutValue("Gadget");
            cells["B3"].PutValue(7890.12);

            // Add a label for the total and a formula to calculate it
            cells["A4"].PutValue("Total Sales");
            cells["B4"].Formula = "=SUM(B2:B3)";

            // Evaluate the formula so the result is stored in the cell
            workbook.CalculateFormula();

            // Create a style that uses the built‑in Accounting number format (two decimal places)
            // According to Aspose.Cells documentation, 39 corresponds to "#,##0.00_);(#,##0.00)"
            Style accountingStyle = workbook.CreateStyle();
            accountingStyle.Number = 39;               // Accounting format with two decimals
            accountingStyle.IsNumberFormatApplied = true; // Ensure the format is applied

            // Apply the style to the total sales cell
            cells["B4"].SetStyle(accountingStyle);

            // Save the workbook
            string outputPath = "TotalSales_Accounting.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook successfully saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
