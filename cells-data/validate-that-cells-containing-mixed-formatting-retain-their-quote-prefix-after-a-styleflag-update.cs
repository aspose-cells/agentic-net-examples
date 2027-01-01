// Title: Check that a cell’s QuotePrefix stays set after applying a partial StyleFlag with mixed formatting using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# retain leading single quote after updating cell style with StyleFlag | how to keep QuotePrefix flag when changing only font color and background in Excel using Aspose | verify QuotePrefix is not cleared after partial style application in .NET workbook | C# Aspose.Cells StyleFlag without QuotePrefix flag preserves original quote prefix | preserve text prefix in cell after applying StyleFlag to change shading in Aspose.Cells
// Tags: quote prefix preservation after styleflag update | partial style application with StyleFlag Aspose.Cells | mixed formatting cell style C# | leading single quote retention Excel Aspose | styleflag fontcolor cellshading only

using System;
using System.Drawing;
using Aspose.Cells;

namespace QuotePrefixValidation
{
    // The example creates a workbook, inserts a cell value prefixed with a single quote, applies an initial style that enables QuotePrefix, then applies a second style using a StyleFlag that modifies only font color and cell shading. After saving and reloading the file, it verifies that the QuotePrefix flag remains true, confirming that the prefix is retained despite the partial style update.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for the temporary workbook files
            const string outputFile = "QuotePrefixValidation.xlsx";

            try
            {
                // -------------------------------------------------
                // 1. Create a new workbook and get the first sheet
                // -------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // -------------------------------------------------
                // 2. Insert a cell with a value that starts with a single quote
                //    (this forces Excel to treat the value as text)
                // -------------------------------------------------
                Cell targetCell = cells["A1"];
                targetCell.PutValue("'12345"); // leading single quote

                // -------------------------------------------------
                // 3. Create an initial style that includes mixed formatting
                //    and enable the QuotePrefix flag
                // -------------------------------------------------
                Style initialStyle = workbook.CreateStyle();
                initialStyle.Font.IsBold = true;
                initialStyle.Font.Color = Color.DarkBlue;
                initialStyle.Font.Size = 12;
                initialStyle.Pattern = BackgroundType.Solid;
                initialStyle.ForegroundColor = Color.LightYellow;
                initialStyle.QuotePrefix = true; // important

                // Apply the initial style to the cell (all properties)
                targetCell.SetStyle(initialStyle);

                // Verify that the QuotePrefix is indeed set before any further changes
                bool beforeFlagQuotePrefix = targetCell.GetStyle().QuotePrefix;
                Console.WriteLine($"Before StyleFlag update – QuotePrefix: {beforeFlagQuotePrefix}");

                // -------------------------------------------------
                // 4. Prepare a second style that changes only some formatting
                //    (e.g., background color and font color) but does NOT touch QuotePrefix
                // -------------------------------------------------
                Style secondStyle = workbook.CreateStyle();
                secondStyle.Font.Color = Color.Red;
                secondStyle.Pattern = BackgroundType.Solid;
                secondStyle.ForegroundColor = Color.LightGreen;
                // Do NOT set QuotePrefix on this style – we want to ensure it stays unchanged

                // -------------------------------------------------
                // 5. Create a StyleFlag that applies only the properties we want to change
                //    (FontColor and CellShading). Do NOT enable QuotePrefix flag.
                // -------------------------------------------------
                StyleFlag flag = new StyleFlag
                {
                    FontColor = true,
                    CellShading = true,
                    // All other flags remain false, especially QuotePrefix
                };

                // Apply the second style using the flag
                targetCell.SetStyle(secondStyle, flag);

                // -------------------------------------------------
                // 6. Save the workbook, reload it, and verify QuotePrefix
                // -------------------------------------------------
                workbook.Save(outputFile, SaveFormat.Xlsx);

                // Reload the workbook to simulate a fresh read
                Workbook reloaded = new Workbook(outputFile);
                Cell reloadedCell = reloaded.Worksheets[0].Cells["A1"];
                bool afterFlagQuotePrefix = reloadedCell.GetStyle().QuotePrefix;

                Console.WriteLine($"After StyleFlag update – QuotePrefix: {afterFlagQuotePrefix}");

                // -------------------------------------------------
                // 7. Validation result
                // -------------------------------------------------
                if (beforeFlagQuotePrefix && afterFlagQuotePrefix)
                {
                    Console.WriteLine("SUCCESS: QuotePrefix was retained after the StyleFlag update.");
                }
                else
                {
                    Console.WriteLine("FAILURE: QuotePrefix was lost after the StyleFlag update.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An exception occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
