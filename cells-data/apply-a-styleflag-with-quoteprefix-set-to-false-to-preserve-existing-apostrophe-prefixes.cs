// Title: How to preserve a leading apostrophe (QuotePrefix) while changing cell font color using StyleFlag in Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# apply a new style while keeping the QuotePrefix flag | How to change the font color of a cell without removing the leading apostrophe using Aspose.Cells | StyleFlag example to preserve QuotePrefix when formatting cells in Aspose.Cells | C# code to set StyleFlag QuotePrefix false in Aspose.Cells workbook | Maintain apostrophe prefix after styling a cell with Aspose.Cells .NET
// Tags: StyleFlag Font true Aspose.Cells | preserve leading apostrophe Aspose.Cells | apply new style without clearing leading apostrophe Aspose.Cells | C# cell font color change Aspose.Cells | Excel apostrophe handling Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;

namespace AsposeCellsStyleFlagQuotePrefixDemo
{
    // The sample creates a workbook, writes a string with a leading apostrophe into cell A1, and initially sets QuotePrefix to true. It then defines a new style that changes the font color to red and builds a StyleFlag with Font = true and QuotePrefix = false. Applying the new style with this flag updates the font while preserving the original QuotePrefix, and the workbook is saved as QuotePrefixPreserved.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // -----------------------------------------------------------------
                // 2. Put a value that starts with a single quote (apostrophe) into A1.
                //    In Excel this forces the cell to treat the content as text.
                // -----------------------------------------------------------------
                Cell cell = worksheet.Cells["A1"];
                cell.PutValue("'12345"); // The leading apostrophe is part of the string.

                // -----------------------------------------------------------------
                // 3. Apply an initial style that explicitly sets QuotePrefix = true.
                //    This mimics a scenario where the cell already has the apostrophe
                //    flag set.
                // -----------------------------------------------------------------
                Style initialStyle = workbook.CreateStyle();
                initialStyle.QuotePrefix = true; // Mark the cell as having a quote prefix.
                cell.SetStyle(initialStyle);

                Console.WriteLine("Step 3 – Initial QuotePrefix flag: " + cell.GetStyle().QuotePrefix);

                // -----------------------------------------------------------------
                // 4. Create a new style that changes the font color to Red.
                //    We want to apply this visual change without altering the
                //    existing QuotePrefix flag.
                // -----------------------------------------------------------------
                Style newStyle = workbook.CreateStyle();
                newStyle.Font.Color = Color.Red;

                // -----------------------------------------------------------------
                // 5. Build a StyleFlag:
                //    - Font = true  (apply font changes)
                //    - QuotePrefix = false (preserve existing apostrophe prefix)
                // -----------------------------------------------------------------
                StyleFlag flag = new StyleFlag
                {
                    Font = true,
                    QuotePrefix = false
                };

                // -----------------------------------------------------------------
                // 6. Apply the new style using the flag. Because QuotePrefix is false
                //    in the flag, the existing QuotePrefix setting on the cell will
                //    remain unchanged.
                // -----------------------------------------------------------------
                cell.SetStyle(newStyle, flag);

                Console.WriteLine("Step 6 – QuotePrefix after applying new style: " + cell.GetStyle().QuotePrefix);

                // -----------------------------------------------------------------
                // 7. Save the workbook to verify the result in Excel.
                // -----------------------------------------------------------------
                string outputPath = "QuotePrefixPreserved.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'. Open it in Excel to see the red font while the leading apostrophe is still preserved.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}
