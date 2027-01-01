// Title: Apply built‑in currency number format with two decimal places to Excel cells using Aspense.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells set currency format $#,##0.00 for a column | How to display SUM result as currency in an Aspose.Cells workbook | Apply built‑in number format 7 to Excel cells with Aspose.Cells .NET | Formatting price column as currency with two decimals in Aspose.Cells C# | Save Excel file with currency‑formatted cells using Aspose.Cells
// Tags: apply built‑in currency style Aspose.Cells | set cell number format to currency C# | format numeric cells as $#,##0.00 Aspose.Cells | currency formatting two decimal places .NET | Excel workbook currency style Aspose.Cells

using System;
using Aspose.Cells;

// The example creates a new workbook, adds item and price data, defines a style with Number = 7 (the built‑in currency format "$#,##0.00_);($#,##0.00)"), applies this style to the price cells in column B, calculates the SUM formula so the total appears as currency, and saves the workbook as CurrencyFormatDemo.xlsx.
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

            // Populate sample data
            cells["A1"].PutValue("Item");
            cells["B1"].PutValue("Price");
            cells["A2"].PutValue("Apple");
            cells["B2"].PutValue(2.5);
            cells["A3"].PutValue("Orange");
            cells["B3"].PutValue(1.8);
            cells["A4"].PutValue("Total:");
            cells["B4"].Formula = "=SUM(B2:B3)";

            // Create a style that displays numbers as currency with two decimal places
            // Number = 7 corresponds to the built‑in currency format "$#,##0.00_);($#,##0.00)"
            Style currencyStyle = workbook.CreateStyle();
            currencyStyle.Number = 7;

            // Apply the style to the cells in column B that contain numeric values
            // Rows are zero‑based; B2 is row 1, column index 1
            for (int row = 1; row <= 3; row++) // B2, B3, B4
            {
                Cell cell = cells[row, 1];
                cell.SetStyle(currencyStyle);
            }

            // Evaluate formulas so that B4 shows the summed value
            workbook.CalculateFormula();

            // Save the workbook
            string outputPath = "CurrencyFormatDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook successfully saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("An error occurred:");
            Console.Error.WriteLine(ex.Message);
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}
