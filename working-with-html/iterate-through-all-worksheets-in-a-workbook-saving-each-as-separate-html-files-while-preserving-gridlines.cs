using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsWorksheetToHtml
{
    class Program
    {
        static void Main(string[] args)
        {
            // ------------------------------------------------------------
            // Validate input arguments
            // ------------------------------------------------------------
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: AsposeCellsWorksheetToHtml <input-workbook-path>");
                return;
            }

            string inputPath = args[0];

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: The file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // ------------------------------------------------------------
                // Load the workbook
                // ------------------------------------------------------------
                Workbook workbook = new Workbook(inputPath);

                // ------------------------------------------------------------
                // Iterate through each worksheet and save it as an individual HTML file
                // ------------------------------------------------------------
                for (int sheetIndex = 0; sheetIndex < workbook.Worksheets.Count; sheetIndex++)
                {
                    try
                    {
                        Worksheet sheet = workbook.Worksheets[sheetIndex];
                        string sheetName = sheet.Name;

                        // Prepare HTML save options
                        HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html)
                        {
                            // Preserve gridlines in the exported HTML
                            ExportGridLines = true,

                            // Export only the active worksheet (the one we are processing)
                            ExportActiveWorksheetOnly = true
                        };

                        // Set the active sheet index for this export
                        workbook.Worksheets.ActiveSheetIndex = sheetIndex;

                        // Build output file name: <originalFileName>_<SheetName>.html
                        string outputFileName = $"{Path.GetFileNameWithoutExtension(inputPath)}_{SanitizeFileName(sheetName)}.html";
                        string outputPath = Path.Combine(Path.GetDirectoryName(inputPath) ?? string.Empty, outputFileName);

                        // Save the single worksheet as HTML
                        workbook.Save(outputPath, htmlOptions);

                        Console.WriteLine($"Worksheet \"{sheetName}\" saved to \"{outputPath}\"");
                    }
                    catch (Exception exSheet)
                    {
                        Console.WriteLine($"Error exporting worksheet at index {sheetIndex}: {exSheet.Message}");
                    }
                }

                Console.WriteLine("All worksheets have been exported successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Removes characters that are invalid in file names.
        /// </summary>
        private static string SanitizeFileName(string name)
        {
            foreach (char c in Path.GetInvalidFileNameChars())
            {
                name = name.Replace(c, '_');
            }
            return name;
        }
    }
}