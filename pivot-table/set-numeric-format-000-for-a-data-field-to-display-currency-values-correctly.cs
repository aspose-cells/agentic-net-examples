// Title: How to format a column as currency using the custom numeric pattern '#,##0.00' with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set custom numeric format '#,##0.00' for a range | apply currency number format without symbol to an Excel column using Aspose.Cells .NET | using StyleFlag to change only the number format in an Aspose.Cells workbook | format price column as '#,##0.00' in a generated Excel file with Aspose.Cells | Aspose.Cells apply custom number format to cells programmatically C#
// Tags: Aspose.Cells numeric formatting API | StyleFlag NumberFormat flag | Range.ApplyStyle method | Excel column formatting Aspose.Cells | currency format without symbol Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// The example creates a workbook, adds item and price data, defines a style with the custom numeric pattern '#,##0.00', and applies it to the price column (B2:B4) using a StyleFlag that targets only the number format. After recalculating the total formula, the workbook is saved as 'CurrencyFormatted.xlsx'.
class Program
{
    static void Main()
    {
        try
        {
            // 1. Create a new workbook and get the first worksheet.
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // 2. Populate sample data.
            cells["A1"].PutValue("Item");
            cells["B1"].PutValue("Price");

            cells["A2"].PutValue("Apple");
            cells["B2"].PutValue(2.5);

            cells["A3"].PutValue("Orange");
            cells["B3"].PutValue(1.8);

            cells["A4"].PutValue("Total:");
            cells["B4"].Formula = "=SUM(B2:B3)";

            // 3. Define numeric format '#,##0.00' (currency style without symbol).
            Style currencyStyle = workbook.CreateStyle();
            currencyStyle.Custom = "#,##0.00";

            // Apply only the number format part of the style.
            StyleFlag styleFlag = new StyleFlag();
            styleFlag.NumberFormat = true;

            // 4. Apply the style to the price column (B2:B4).
            Aspose.Cells.Range priceRange = worksheet.Cells.CreateRange("B2:B4");
            priceRange.ApplyStyle(currencyStyle, styleFlag);

            // 5. Calculate any formulas (e.g., the total).
            workbook.CalculateFormula();

            // 6. Save the workbook to a file in the current directory.
            string outputPath = Path.Combine(Environment.CurrentDirectory, "CurrencyFormatted.xlsx");
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook successfully saved to: {outputPath}");
        }
        catch (Exception ex)
        {
            // Report any unexpected errors without hiding them.
            Console.Error.WriteLine($"An error occurred: {ex.Message}");
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}
