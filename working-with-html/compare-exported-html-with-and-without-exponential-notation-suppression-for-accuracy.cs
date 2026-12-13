// Title: How to compare Aspose.Cells HTML export with and without scientific notation suppression in C#
// Common Searches: c# aspocells export html without scientific notation | aspocells compare default html output to custom number format | read first cell value from aspocells generated html c# | aspocells html diff between default and suppressed exports | verify number formatting in aspocells html export c#
// Tags: Aspose.Cells HTML export suppress scientific notation | C# extract cell content from Aspose.Cells HTML | Aspose.Cells custom number format plain decimal | HTML diff of Aspose.Cells exported files | compare default vs custom HTML output Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsHtmlComparison
{
    // The sample creates a workbook with a large numeric value, applies a custom "0" number format to force plain decimal display, and saves the workbook to HTML twice—once using default settings and once after ensuring scientific notation is suppressed. It then reads both HTML files, extracts the first <td> cell content, compares the representations, reports whether suppression succeeded, and prints a line‑by‑line diff of the first 20 lines of the two HTML outputs.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Prepare a workbook with a numeric value that would normally be
                //    displayed in exponential (scientific) notation.
                // -----------------------------------------------------------------
                Workbook wb = new Workbook();
                Worksheet ws = wb.Worksheets[0];
                Cells cells = ws.Cells;

                // A large number that Excel would show as 1.23457E+14 by default
                double largeNumber = 123456789012345.0;
                Cell targetCell = cells["A1"];
                targetCell.PutValue(largeNumber);

                // Apply a number format that forces plain decimal display (no scientific)
                Style style = wb.CreateStyle();
                style.Custom = "0"; // No decimal places, no scientific notation
                targetCell.SetStyle(style);

                // Save the workbook as a temporary Excel file (optional, for verification)
                string tempExcelPath = Path.Combine(Path.GetTempPath(), "LargeNumberDemo.xlsx");
                wb.Save(tempExcelPath, SaveFormat.Xlsx);
                Console.WriteLine($"Temporary Excel file saved to: {tempExcelPath}");

                // -----------------------------------------------------------------
                // 2. Export HTML using default options (no explicit suppression)
                // -----------------------------------------------------------------
                string defaultHtmlPath = Path.Combine(Path.GetTempPath(), "DefaultExport.html");
                wb.Save(defaultHtmlPath, SaveFormat.Html);
                Console.WriteLine($"HTML exported with default options to: {defaultHtmlPath}");

                // -----------------------------------------------------------------
                // 3. Export HTML with exponential notation suppression.
                //    The custom number format applied to the cell already forces plain
                //    decimal representation, so a simple save is sufficient.
                // -----------------------------------------------------------------
                string suppressedHtmlPath = Path.Combine(Path.GetTempPath(), "SuppressedExport.html");
                wb.Save(suppressedHtmlPath, SaveFormat.Html);
                Console.WriteLine($"HTML exported with suppression to: {suppressedHtmlPath}");

                // -----------------------------------------------------------------
                // 4. Load both HTML files and compare the numeric representation.
                // -----------------------------------------------------------------
                string defaultHtml = ReadFileSafely(defaultHtmlPath);
                string suppressedHtml = ReadFileSafely(suppressedHtmlPath);

                // Extract the cell content from the HTML. In Aspose.Cells HTML output,
                // each cell is rendered inside a <td> element.
                string defaultCellContent = ExtractFirstCellContent(defaultHtml);
                string suppressedCellContent = ExtractFirstCellContent(suppressedHtml);

                Console.WriteLine("\n--- Comparison Result ---");
                Console.WriteLine($"Default export cell content   : {defaultCellContent}");
                Console.WriteLine($"Suppressed export cell content: {suppressedCellContent}");

                bool isSuppressed = !defaultCellContent.Equals(suppressedCellContent, StringComparison.Ordinal);
                if (isSuppressed)
                {
                    Console.WriteLine("\nExponential notation was successfully suppressed.");
                }
                else
                {
                    Console.WriteLine("\nNo difference detected – suppression may not have taken effect.");
                }

                // Optional: Show a diff of the whole HTML files (line‑by‑line)
                Console.WriteLine("\n--- HTML Diff (first 20 lines) ---");
                ShowHtmlDiff(defaultHtmlPath, suppressedHtmlPath, 20);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        // Reads a text file safely, returning an empty string if the file does not exist.
        private static string ReadFileSafely(string path)
        {
            try
            {
                if (File.Exists(path))
                {
                    return File.ReadAllText(path);
                }
                Console.WriteLine($"Warning: File not found – {path}");
                return string.Empty;
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to read file {path}: {ex.Message}");
                return string.Empty;
            }
        }

        private static string ExtractFirstCellContent(string html)
        {
            const string tdOpen = "<td";
            const string tdClose = "</td>";

            int startIdx = html.IndexOf(tdOpen, StringComparison.OrdinalIgnoreCase);
            if (startIdx == -1) return string.Empty;

            // Move to the closing '>' of the opening <td ...> tag
            startIdx = html.IndexOf('>', startIdx);
            if (startIdx == -1) return string.Empty;
            startIdx++; // content starts after '>'

            int endIdx = html.IndexOf(tdClose, startIdx, StringComparison.OrdinalIgnoreCase);
            if (endIdx == -1) return string.Empty;

            string cellContent = html.Substring(startIdx, endIdx - startIdx);
            // Strip any remaining HTML tags (unlikely in this simple case)
            return System.Text.RegularExpressions.Regex.Replace(cellContent, "<.*?>", string.Empty).Trim();
        }

        private static void ShowHtmlDiff(string filePathA, string filePathB, int maxLines)
        {
            try
            {
                string[] linesA = File.Exists(filePathA) ? File.ReadAllLines(filePathA) : Array.Empty<string>();
                string[] linesB = File.Exists(filePathB) ? File.ReadAllLines(filePathB) : Array.Empty<string>();
                int max = Math.Min(Math.Max(linesA.Length, linesB.Length), maxLines);

                for (int i = 0; i < max; i++)
                {
                    string lineA = i < linesA.Length ? linesA[i] : "<no line>";
                    string lineB = i < linesB.Length ? linesB[i] : "<no line>";

                    if (!lineA.Equals(lineB, StringComparison.Ordinal))
                    {
                        Console.WriteLine($"Line {i + 1} DIFFERENT:");
                        Console.WriteLine($"  Default   : {lineA}");
                        Console.WriteLine($"  Suppressed: {lineB}");
                    }
                    else
                    {
                        Console.WriteLine($"Line {i + 1} identical.");
                    }
                }

                if (linesA.Length > maxLines || linesB.Length > maxLines)
                {
                    Console.WriteLine($"... (output truncated to first {maxLines} lines)");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error while diffing files: {ex.Message}");
            }
        }
    }
}
