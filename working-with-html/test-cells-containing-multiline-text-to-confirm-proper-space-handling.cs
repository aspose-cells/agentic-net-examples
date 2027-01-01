// Title: Verify that multi‑line cell text retains leading and trailing spaces and wrapping with Aspose.Cells for .NET
// Common Searches: Aspose.Cells .NET check that cell A1 preserves spaces in a multi‑line string after saving | C# verify text wrapping and exact line breaks in an Excel cell using Aspose.Cells | How to test leading and trailing spaces in a multi‑line Excel cell with Aspose.Cells | Validate that IsTextWrapped stays true after reloading a workbook in Aspose.Cells | Compare original and loaded multi‑line cell value including spaces in C# Aspose.Cells
// Tags: verify multi‑line cell text Aspose.Cells | preserve leading trailing spaces Excel C# | check IsTextWrapped flag Aspose.Cells | auto‑fit row height for multi‑line text Aspose.Cells | compare cell string value after reload Aspose.Cells

using System;
using Aspose.Cells;

namespace MultiLineCellSpaceHandlingDemo
{
    // The example creates a workbook, writes a multi‑line string with intentional leading and trailing spaces into cell A1, enables text wrapping, auto‑fits the row height, saves the file, reloads it, and then confirms that the loaded string (including spaces and line breaks) and the IsTextWrapped style property exactly match the original values.
    class Program
    {
        static int Main(string[] args)
        {
            const string outputPath = "MultiLineCellDemo.xlsx";

            try
            {
                // 1. Create a new workbook and get the first worksheet.
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // 2. Define multi‑line text with intentional leading/trailing spaces.
                //    Use Environment.NewLine to ensure platform‑independent line breaks.
                string multiLineText = "First line with trailing spaces   " + Environment.NewLine +
                                       "   Second line with leading spaces" + Environment.NewLine +
                                       "Third line without extra spaces";

                // 3. Put the text into cell A1.
                Cell targetCell = cells["A1"];
                targetCell.PutValue(multiLineText);

                // 4. Enable text wrapping for the cell.
                Style cellStyle = targetCell.GetStyle();
                cellStyle.IsTextWrapped = true;
                targetCell.SetStyle(cellStyle);

                // 5. Auto‑fit the row height so that all lines become visible.
                worksheet.AutoFitRow(0);

                // 6. Save the workbook.
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");

                // 7. Reload the workbook to verify persistence.
                Workbook loadedWorkbook = new Workbook(outputPath);
                Worksheet loadedWorksheet = loadedWorkbook.Worksheets[0];
                Cell loadedCell = loadedWorksheet.Cells["A1"];

                // 8. Retrieve the text and style from the loaded cell.
                string loadedText = loadedCell.StringValue;
                bool isWrapped = loadedCell.GetStyle().IsTextWrapped;

                // 9. Verify that the text matches exactly (including spaces and line breaks).
                bool textMatches = string.Equals(multiLineText, loadedText, StringComparison.Ordinal);
                // 10. Verify that text wrapping is still enabled.
                bool wrapMatches = isWrapped == true;

                // 11. Output verification results.
                Console.WriteLine("\nVerification Results:");
                Console.WriteLine($"- Text matches original: {(textMatches ? "PASS" : "FAIL")}");
                if (!textMatches)
                {
                    Console.WriteLine("  Expected:");
                    Console.WriteLine($"\"{EscapeVisible(multiLineText)}\"");
                    Console.WriteLine("  Loaded:");
                    Console.WriteLine($"\"{EscapeVisible(loadedText)}\"");
                }

                Console.WriteLine($"- IsTextWrapped is true: {(wrapMatches ? "PASS" : "FAIL")}");
                if (!wrapMatches)
                {
                    Console.WriteLine($"  Loaded IsTextWrapped value: {isWrapped}");
                }

                // 12. Return appropriate exit code.
                if (textMatches && wrapMatches)
                {
                    Console.WriteLine("\nAll checks passed.");
                    return 0;
                }
                else
                {
                    Console.WriteLine("\nOne or more checks failed.");
                    return 1;
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An unexpected error occurred:");
                Console.Error.WriteLine(ex);
                return -1;
            }
        }

        private static string EscapeVisible(string input)
        {
            if (input == null) return "null";
            return input
                .Replace("\r", "\\r")
                .Replace("\n", "\\n")
                .Replace("\t", "\\t")
                .Replace(" ", "·"); // dot represents a space
        }
    }
}
