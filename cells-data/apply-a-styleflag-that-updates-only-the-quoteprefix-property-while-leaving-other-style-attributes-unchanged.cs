// Title: How to use Aspose.Cells StyleFlag to change only the QuotePrefix of a cell in C# without affecting other formatting
// Common Searches: Aspose.Cells C# set QuotePrefix flag only on a single cell | Apply StyleFlag to modify QuotePrefix while keeping existing cell style unchanged | Change cell to text using QuotePrefix in Aspose.Cells without altering other style attributes | C# Aspose.Cells example for updating the QuotePrefix property with StyleFlag | Preserve cell formatting while toggling QuotePrefix with Aspose.Cells
// Tags: Aspose.Cells StyleFlag QuotePrefix | selective cell style update C# | preserve existing formatting Aspose.Cells | set cell as text QuotePrefix Aspose | StyleFlag usage example Aspose.Cells

using System;
using Aspose.Cells;

// Demonstrates creating a workbook, writing a value to cell A1, and using a StyleFlag that enables only the QuotePrefix property to toggle the cell's text treatment on and off while leaving all other style attributes untouched, saving separate files for each state.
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

            // Target cell
            Cell cell = cells["A1"];
            cell.PutValue("123456"); // Value that looks like a number

            // -----------------------------------------------------------------
            // 1) Apply QuotePrefix = true (treat as text)
            // -----------------------------------------------------------------
            // Create a style with QuotePrefix set to true
            Style style = workbook.CreateStyle();
            style.QuotePrefix = true;

            // Create a StyleFlag that enables only the QuotePrefix property
            StyleFlag flag = new StyleFlag
            {
                QuotePrefix = true   // all other flags remain false
            };

            // Apply the style to the cell using the flag
            cell.SetStyle(style, flag);

            // Verify the applied style
            Console.WriteLine("After setting QuotePrefix = true:");
            Console.WriteLine($"QuotePrefix flag on cell: {cell.GetStyle().QuotePrefix}");
            Console.WriteLine($"Cell displayed value (Excel will treat as text).");

            // Save the workbook
            string fileTrue = "QuotePrefixTrue.xlsx";
            workbook.Save(fileTrue);
            Console.WriteLine($"Workbook saved as \"{fileTrue}\".");

            // -----------------------------------------------------------------
            // 2) Change QuotePrefix to false while keeping other attributes unchanged
            // -----------------------------------------------------------------
            // Update the style object
            style.QuotePrefix = false;

            // The flag still has QuotePrefix = true so the change will be applied
            cell.SetStyle(style, flag);

            // Verify the change
            Console.WriteLine("\nAfter setting QuotePrefix = false:");
            Console.WriteLine($"QuotePrefix flag on cell: {cell.GetStyle().QuotePrefix}");

            // Save the workbook again
            string fileFalse = "QuotePrefixFalse.xlsx";
            workbook.Save(fileFalse);
            Console.WriteLine($"Workbook saved as \"{fileFalse}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
