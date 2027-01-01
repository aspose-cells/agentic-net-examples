// Title: Validate and handle invalid TableCssId values when exporting an Excel workbook to HTML using Aspose.Cells for .NET
// Common Searches: C# code to validate TableCssId before using HtmlSaveOptions in Aspose.Cells | how to catch ArgumentException for invalid TableCssId while converting Excel to HTML | example of regex validation for CSS id in Aspose.Cells HtmlSaveOptions | error handling for TableCssId parameter in Aspose.Cells HTML export | command line tool to convert Excel to HTML with custom table CSS id validation
// Tags: Aspose.Cells HtmlSaveOptions TableCssId validation | C# regex CSS identifier validation | ArgumentException handling Aspose.Cells HTML export | Excel to HTML conversion with custom table CSS id | command‑line Excel to HTML Aspose.Cells

using System;
using System.IO;
using System.Text.RegularExpressions;
using Aspose.Cells;

namespace AsposeCellsTableCssIdDemo
{
    // The sample program demonstrates how to validate a TableCssId string using a regular‑expression check and length limit before assigning it to HtmlSaveOptions.TableCssId. It includes robust exception handling that catches ArgumentException for invalid identifiers and reports a clear, descriptive error, while also handling any other unexpected exceptions during the Excel‑to‑HTML conversion.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate argument count
            if (args.Length < 3)
            {
                Console.WriteLine("Usage: AsposeCellsTableCssIdDemo <inputExcelPath> <TableCssId> <outputHtmlPath>");
                return;
            }

            string inputPath = args[0];
            string tableCssId = args[1];
            string outputPath = args[2];

            // Verify the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: The input Excel file '{inputPath}' does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Create HtmlSaveOptions and set the TableCssId with validation
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions();

                // Perform validation before assigning
                ValidateTableCssId(tableCssId);

                // If validation passes, assign the value
                htmlOptions.TableCssId = tableCssId;

                // Save the workbook as HTML using the configured options
                workbook.Save(outputPath, htmlOptions);

                Console.WriteLine($"Workbook successfully saved to HTML at '{outputPath}' with TableCssId = '{tableCssId}'.");
            }
            catch (ArgumentException argEx)
            {
                // This block catches validation errors for TableCssId
                string message = $"Invalid TableCssId value '{tableCssId}'. Reason: {argEx.Message}";
                Console.WriteLine(message);
                Console.Error.WriteLine(message);
            }
            catch (Exception ex)
            {
                // General exception handling for any other unexpected errors
                string message = $"An unexpected error occurred: {ex.Message}";
                Console.WriteLine(message);
                Console.Error.WriteLine(message);
            }
        }

        /// <param name="cssId">The TableCssId to validate.</param>
        private static void ValidateTableCssId(string cssId)
        {
            if (string.IsNullOrWhiteSpace(cssId))
            {
                throw new ArgumentException("TableCssId cannot be null, empty, or consist only of whitespace.");
            }

            // CSS identifiers must start with a letter (a‑z, A‑Z) or underscore,
            // and can be followed by letters, digits, hyphens, underscores, or Unicode characters.
            // For simplicity, we enforce the common ASCII rule.
            const string pattern = @"^[A-Za-z_][A-Za-z0-9_\-]*$";

            if (!Regex.IsMatch(cssId, pattern))
            {
                throw new ArgumentException(
                    "TableCssId must start with a letter or underscore and may contain only letters, digits, hyphens, or underscores.");
            }

            // Additional optional check: length limit (CSS identifiers are limited to 255 characters in many browsers)
            if (cssId.Length > 255)
            {
                throw new ArgumentException("TableCssId exceeds the maximum allowed length of 255 characters.");
            }
        }
    }
}
