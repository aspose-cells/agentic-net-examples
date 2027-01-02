using System;
using System.IO;
using System.Text.RegularExpressions;
using Aspose.Cells;

namespace HtmlImportScriptRemoval
{
    class Program
    {
        /// <summary>
        /// Removes all <script> tags from a given HTML string.
        /// </summary>
        /// <param name="html">The original HTML content.</param>
        /// <returns>HTML without any <script> elements.</returns>
        private static string StripScriptTags(string html)
        {
            if (string.IsNullOrEmpty(html))
                return html;

            // Regex to match <script ...>...</script> (case‑insensitive, single‑line)
            const string pattern = @"<script\b[^>]*?>.*?</script>";
            return Regex.Replace(html, pattern, string.Empty, RegexOptions.IgnoreCase | RegexOptions.Singleline);
        }

        /// <summary>
        /// Loads an HTML file into a Workbook, removes script tags from every cell that contains HTML,
        /// and saves the cleaned workbook.
        /// </summary>
        /// <param name="inputHtmlPath">Path to the source HTML file.</param>
        /// <param name="outputXlsxPath">Path where the cleaned workbook will be saved.</param>
        private static void ProcessHtml(string inputHtmlPath, string outputXlsxPath)
        {
            if (!File.Exists(inputHtmlPath))
                throw new FileNotFoundException($"Input HTML file not found: {inputHtmlPath}");

            try
            {
                // Load the HTML file using HtmlLoadOptions.
                HtmlLoadOptions loadOptions = new HtmlLoadOptions();
                Workbook workbook = new Workbook(inputHtmlPath, loadOptions);

                // Iterate through all worksheets, rows and columns.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Cells cells = sheet.Cells;
                    int maxRow = cells.MaxDataRow;
                    int maxCol = cells.MaxDataColumn;

                    for (int row = 0; row <= maxRow; row++)
                    {
                        for (int col = 0; col <= maxCol; col++)
                        {
                            Cell cell = cells[row, col];
                            if (cell == null || cell.Type != CellValueType.IsString)
                                continue;

                            string original = cell.StringValue;
                            if (string.IsNullOrEmpty(original))
                                continue;

                            // If the cell contains HTML, strip script tags.
                            if (original.IndexOf("<script", StringComparison.OrdinalIgnoreCase) >= 0)
                            {
                                string cleaned = StripScriptTags(original);
                                if (!cleaned.Equals(original, StringComparison.Ordinal))
                                {
                                    cell.PutValue(cleaned);
                                }
                            }
                        }
                    }
                }

                // Save the cleaned workbook.
                workbook.Save(outputXlsxPath, SaveFormat.Xlsx);
            }
            catch (Exception ex)
            {
                // Wrap any loading/saving errors with additional context.
                throw new InvalidOperationException($"Failed to process HTML file '{inputHtmlPath}'.", ex);
            }
        }

        static void Main(string[] args)
        {
            try
            {
                if (args.Length < 2)
                {
                    Console.WriteLine("Usage: HtmlImportScriptRemoval <inputHtmlPath> <outputXlsxPath>");
                    return;
                }

                string inputHtml = args[0];
                string outputXlsx = args[1];

                ProcessHtml(inputHtml, outputXlsx);
                Console.WriteLine($"HTML imported and script tags removed successfully. Output saved to: {outputXlsx}");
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