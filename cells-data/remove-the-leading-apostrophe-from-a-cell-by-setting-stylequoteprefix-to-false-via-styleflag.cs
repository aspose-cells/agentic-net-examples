// Title: How to remove a leading apostrophe from an Excel cell using Aspose.Cells for .NET by toggling Style.QuotePrefix with a StyleFlag (C#)
// Common Searches: Aspose.Cells C# remove leading apostrophe from cell | Set Style.QuotePrefix false with StyleFlag in Aspose.Cells | Clear text prefix apostrophe in Excel using Aspose.Cells .NET | Programmatically disable quote prefix for a cell in Aspose.Cells | Change cell style to hide leading apostrophe Aspose.Cells C#
// Tags: Aspose.Cells StyleFlag QuotePrefix | remove leading apostrophe Excel Aspose.Cells | C# Aspose.Cells cell style without quote prefix | Aspose.Cells toggle QuotePrefix property | Excel text prefix handling Aspose.Cells .NET

using System;
using Aspose.Cells;

namespace QuotePrefixDemo
{
    // The example creates a workbook, writes a value with a leading apostrophe into cell B2, applies a style with QuotePrefix = true, then removes the apostrophe by applying a style where QuotePrefix = false using a StyleFlag, and saves both the prefixed and cleaned versions while printing the raw cell values.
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
                // Step 1: Put a value that starts with a leading apostrophe.
                // In Excel this forces the cell to treat the content as text.
                // ------------------------------------------------------------
                const string cellName = "B2";
                cells[cellName].PutValue("'12345"); // leading apostrophe

                // Verify the raw string stored in the cell (it includes the apostrophe)
                Console.WriteLine($"Initial raw value in {cellName}: \"{cells[cellName].StringValue}\"");

                // ------------------------------------------------------------
                // Step 2: Apply a style that sets QuotePrefix = true.
                // This mirrors the default Excel behaviour when a leading apostrophe is entered.
                // ------------------------------------------------------------
                Style styleWithPrefix = workbook.CreateStyle();
                styleWithPrefix.QuotePrefix = true;               // enable the flag in the style
                StyleFlag flagApplyPrefix = new StyleFlag
                {
                    QuotePrefix = true                               // tell SetStyle to apply QuotePrefix
                };
                cells[cellName].SetStyle(styleWithPrefix, flagApplyPrefix);

                // Save the workbook showing the leading apostrophe effect
                string withPrefixPath = "Cell_With_QuotePrefix.xlsx";
                workbook.Save(withPrefixPath);
                Console.WriteLine($"Workbook saved with leading apostrophe: {withPrefixPath}");

                // ------------------------------------------------------------
                // Step 3: Remove the leading apostrophe by setting QuotePrefix = false.
                // We create a new style (or reuse the existing one) with QuotePrefix = false
                // and apply it using a StyleFlag that has QuotePrefix = true.
                // ------------------------------------------------------------
                Style styleWithoutPrefix = workbook.CreateStyle();
                styleWithoutPrefix.QuotePrefix = false;           // remove the flag
                StyleFlag flagRemovePrefix = new StyleFlag
                {
                    QuotePrefix = true                               // ensure the property is applied
                };
                cells[cellName].SetStyle(styleWithoutPrefix, flagRemovePrefix);

                // After removing the QuotePrefix, the cell's displayed value no longer shows the apostrophe.
                // The underlying string value also loses the leading apostrophe.
                Console.WriteLine($"After removing QuotePrefix, raw value in {cellName}: \"{cells[cellName].StringValue}\"");

                // Save the workbook without the leading apostrophe
                string withoutPrefixPath = "Cell_Without_QuotePrefix.xlsx";
                workbook.Save(withoutPrefixPath);
                Console.WriteLine($"Workbook saved without leading apostrophe: {withoutPrefixPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
