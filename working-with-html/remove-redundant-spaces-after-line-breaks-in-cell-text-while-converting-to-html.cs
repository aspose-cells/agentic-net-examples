// Title: C# – Remove redundant spaces after line breaks in Excel cell text before exporting to HTML with Aspose.Cells
// Common Searches: how to trim spaces after newline characters in Excel cells when converting to HTML with Aspose.Cells C# | Aspose.Cells C# remove whitespace following line breaks in cell values before HTML export | regex to clean line break spaces in Excel workbook cells using Aspose.Cells | C# code to eliminate extra spaces after CRLF in Excel sheet and generate HTML | export Excel to HTML without extra spaces after line breaks using Aspose.Cells
// Tags: line break whitespace cleanup Aspose.Cells | cell string trimming before HTML export | regex newline space removal C# | Aspose.Cells HTML export formatting | process string cells workbook

using System;
using System.IO;
using System.Text.RegularExpressions;
using Aspose.Cells;

namespace RemoveRedundantSpacesAfterLineBreaks
{
    // The example loads an Excel workbook, iterates through all string cells, and uses a regular expression to replace any line‑break (\n or \r\n) followed by one or more whitespace characters with a single line‑break. Modified cell values are written back, and the workbook is saved as a self‑contained HTML file using HtmlSaveOptions.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input Excel file and output HTML file
            string inputPath = "input.xlsx";
            string outputPath = "output.html";

            // Ensure the input file exists; if not, create a sample workbook
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a sample workbook.");

                Workbook sampleWb = new Workbook();
                Worksheet sampleWs = sampleWb.Worksheets[0];

                // Sample text containing line breaks followed by redundant spaces
                string sampleText = "First line\n   Second line\r\n  Third line\n    Fourth line";
                sampleWs.Cells["A1"].PutValue(sampleText);
                sampleWs.Cells["B2"].PutValue("No line break here");
                sampleWs.Cells["C3"].PutValue("Line with\r\n   spaces after CRLF");

                sampleWb.Save(inputPath);
                Console.WriteLine($"Sample workbook saved to \"{inputPath}\".");
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Iterate through all worksheets and cells
                foreach (Worksheet worksheet in workbook.Worksheets)
                {
                    Cells cells = worksheet.Cells;

                    // Use the Cells iterator to visit each cell that contains data
                    foreach (Cell cell in cells)
                    {
                        // Process only string cells
                        if (cell.Type == CellValueType.IsString)
                        {
                            string originalText = cell.StringValue;

                            // Replace any line break (\n or \r\n) followed by one or more spaces/tabs with a single line break
                            // Pattern explanation:
                            //   \r?\n   -> matches LF or CRLF
                            //   \s+    -> one or more whitespace characters (spaces, tabs, etc.)
                            string cleanedText = Regex.Replace(originalText, @"\r?\n\s+", "\n");

                            // If changes were made, write the cleaned text back to the cell
                            if (!string.Equals(originalText, cleanedText, StringComparison.Ordinal))
                            {
                                cell.PutValue(cleanedText);
                            }
                        }
                    }
                }

                // Prepare HTML save options (optional customizations can be added here)
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    // Export only the active worksheet to keep the output concise for this demo
                    ExportActiveWorksheetOnly = true,

                    // Ensure that the generated HTML is self‑contained (images as base64)
                    ExportImagesAsBase64 = true
                };

                // Save the workbook as HTML
                workbook.Save(outputPath, htmlOptions);

                Console.WriteLine($"Workbook successfully converted to HTML with redundant spaces removed.");
                Console.WriteLine($"Output file: {Path.GetFullPath(outputPath)}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during processing:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
