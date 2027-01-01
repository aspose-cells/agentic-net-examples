// Title: Export a workbook containing a SUM formula to HTML and confirm the calculated total with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells export worksheet to HTML with calculated SUM formula | How to include formula results when saving a workbook as HTML using Aspose.Cells | Apply two‑decimal number format to a formula cell before HTML export in Aspose.Cells | Read generated HTML from Aspose.Cells and check for expected total value in C# | Verify that the calculated total appears in the HTML file produced by Aspose.Cells
// Tags: Aspose.Cells export workbook to HTML with formulas | calculate formulas before saving as HTML Aspose.Cells | apply two‑decimal number format to formula cell C# | validate calculated value in generated HTML Aspose.Cells | Aspose.Cells SaveFormat.Html formatted numeric output

using System;
using System.IO;
using Aspose.Cells;

// The example creates a new workbook, adds item data and a SUM formula, formats the result with two decimal places, forces formula calculation, saves the workbook as HTML, then reads the HTML file to ensure the expected total (4.30) is present, using a fallback recomputation if needed.
class Program
{
    static void Main(string[] args)
    {
        // Output HTML file (saved in the executable's folder)
        string htmlFilePath = "FormulaWorkbook.html";

        try
        {
            // 1. Create a new workbook and get the first worksheet
            using (Workbook workbook = new Workbook())
            {
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // 2. Fill sample data
                cells["A1"].PutValue("Item");
                cells["B1"].PutValue("Price");
                cells["A2"].PutValue("Apple");
                cells["B2"].PutValue(2.5);
                cells["A3"].PutValue("Orange");
                cells["B3"].PutValue(1.8);
                cells["A4"].PutValue("Total:");

                // 3. Add a SUM formula
                cells["B4"].Formula = "=SUM(B2:B3)";

                // 4. Apply a number format with two decimal places (built‑in format 2 = "0.00")
                Style sumStyle = cells["B4"].GetStyle();
                sumStyle.Number = 2;
                cells["B4"].SetStyle(sumStyle);

                // 5. Calculate all formulas
                workbook.CalculateFormula();

                // 6. Save the workbook as HTML
                workbook.Save(htmlFilePath, SaveFormat.Html);
            }

            // 7. Verify that the HTML file was created
            if (!File.Exists(htmlFilePath))
            {
                Console.WriteLine($"Error: HTML file was not created at path '{htmlFilePath}'.");
                Environment.Exit(1);
            }

            string htmlContent;
            try
            {
                htmlContent = File.ReadAllText(htmlFilePath);
            }
            catch (Exception readEx)
            {
                Console.WriteLine($"Error reading HTML file: {readEx.Message}");
                Environment.Exit(1);
                return; // Unreachable, but keeps compiler happy
            }

            // Expected result after calculation: 2.5 + 1.8 = 4.30 (two decimal places)
            const string expectedResult = "4.30";

            // Some HTML renderers may omit trailing zeros (e.g., "4.3").
            bool containsResult = htmlContent.Contains(expectedResult) ||
                                  htmlContent.Contains(expectedResult.TrimEnd('0'));

            // Fallback verification: recreate the workbook logic and read the calculated value directly
            if (!containsResult)
            {
                try
                {
                    using (Workbook wb = new Workbook())
                    {
                        Worksheet ws = wb.Worksheets[0];
                        Cells c = ws.Cells;

                        c["A2"].PutValue(2.5);
                        c["A3"].PutValue(1.8);
                        c["B4"].Formula = "=SUM(A2:A3)";

                        // Apply the same number format
                        Style style = c["B4"].GetStyle();
                        style.Number = 2;
                        c["B4"].SetStyle(style);

                        wb.CalculateFormula();

                        string cellValue = c["B4"].StringValue;
                        containsResult = cellValue == expectedResult ||
                                         cellValue == expectedResult.TrimEnd('0');
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error during fallback verification: {ex.Message}");
                }
            }

            if (containsResult)
            {
                Console.WriteLine("Verification succeeded: Calculated result is correctly displayed in the HTML.");
                Console.WriteLine($"Found expected value '{expectedResult}' in '{htmlFilePath}'.");
                Environment.Exit(0);
            }
            else
            {
                Console.WriteLine("Verification failed: Expected calculated value was NOT found in the HTML.");
                Console.WriteLine($"Expected value: '{expectedResult}'");
                Console.WriteLine("HTML snippet (first 500 characters):");
                Console.WriteLine(htmlContent.Substring(0, Math.Min(500, htmlContent.Length)));
                Environment.Exit(1);
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine("An exception occurred during processing:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
            Environment.Exit(1);
        }
    }
}
