// Title: How to use Aspose.Cells StyleFlag with QuotePrefix to add a leading apostrophe to a cell value in C#
// Common Searches: Aspose.Cells C# add leading apostrophe to numeric cell using StyleFlag | Set QuotePrefix property on a cell with Aspose.Cells .NET | Treat zip code as text in Excel using Aspose.Cells StyleFlag QuotePrefix | Apply a style with QuotePrefix flag to a worksheet cell in C# | Save workbook after applying QuotePrefix style with Aspose.Cells
// Tags: Aspose.Cells StyleFlag QuotePrefix C# | add leading apostrophe Excel Aspose.Cells | treat numeric value as text Aspose.Cells | apply cell style with flag Aspose.Cells | save workbook with QuotePrefix Aspose

using System;
using Aspose.Cells;

namespace QuotePrefixDemo
{
    // The example creates a workbook, writes a numeric value to cell A1, defines a style with QuotePrefix enabled, creates a StyleFlag that activates only QuotePrefix, applies the style to the cell, verifies the flag, and saves the file as an XLSX, resulting in a leading apostrophe that forces Excel to treat the value as text.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Put a numeric value that we want to treat as text (e.g., a zip code)
                Cell targetCell = cells["A1"];
                targetCell.PutValue(12345);

                // Create a style and enable the QuotePrefix property.
                // This tells Excel that the cell's value should be prefixed with a single quote.
                Style quoteStyle = workbook.CreateStyle();
                quoteStyle.QuotePrefix = true;

                // Create a StyleFlag and enable only the QuotePrefix flag.
                StyleFlag flag = new StyleFlag
                {
                    QuotePrefix = true
                };

                // Apply the style to the cell using the flag.
                // SetStyle applies the style according to the flags set in the StyleFlag.
                targetCell.SetStyle(quoteStyle, flag);

                // Verify that the style was applied
                bool isPrefixSet = targetCell.GetStyle().QuotePrefix;
                Console.WriteLine($"QuotePrefix applied: {isPrefixSet}");

                // Save the workbook to a file
                string outputPath = "QuotePrefixResult.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'. Open it in Excel to see the leading apostrophe.");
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
