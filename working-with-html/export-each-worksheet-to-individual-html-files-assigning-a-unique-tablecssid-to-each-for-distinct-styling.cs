// Title: Export each Excel worksheet to a separate HTML file with a unique TableCssId using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells export individual worksheets to separate HTML files | how to assign a unique TableCssId for each worksheet when saving as HTML with Aspose.Cells | Aspose.Cells HtmlSaveOptions ExportActiveWorksheetOnly example in .NET | sanitize worksheet names for safe HTML file names using Aspose.Cells | generate distinct HTML table IDs per worksheet in a C# Aspose.Cells project
// Tags: export worksheet to html Aspose.Cells | HtmlSaveOptions TableCssId configuration | ExportActiveWorksheetOnly option usage | filename sanitization for html output | unique html table id per worksheet

using System;
using System.IO;
using Aspose.Cells;

namespace ExportWorksheetsToHtml
{
    // The sample loads an Excel workbook, loops through all worksheets, and saves each one as an individual HTML file. HtmlSaveOptions is configured to export only the active sheet and to assign a unique TableCssId based on the sheet index and a sanitized sheet name. Helper methods ensure file names and HTML IDs are valid, producing distinct HTML files that can be styled separately.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: ExportWorksheetsToHtml <excel-file-path>");
                return;
            }

            string excelPath = args[0];

            if (!File.Exists(excelPath))
            {
                Console.WriteLine($"Error: The file \"{excelPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(excelPath);
                int sheetCount = workbook.Worksheets.Count;

                Console.WriteLine($"Workbook loaded successfully. Contains {sheetCount} worksheet(s).");

                // Directory for output HTML files (same folder as the source file)
                string outputDirectory = Path.GetDirectoryName(Path.GetFullPath(excelPath)) ?? Directory.GetCurrentDirectory();
                string baseFileName = Path.GetFileNameWithoutExtension(excelPath);

                for (int i = 0; i < sheetCount; i++)
                {
                    // Activate the current worksheet
                    workbook.Worksheets.ActiveSheetIndex = i;
                    Worksheet sheet = workbook.Worksheets[i];

                    // Prepare HTML save options
                    HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                    {
                        // Export only the active worksheet
                        ExportActiveWorksheetOnly = true,

                        // Assign a unique TableCssId for distinct styling
                        // The TableCssId is used as the id attribute of the <table> element in the generated HTML.
                        TableCssId = $"tbl_{i}_{SanitizeId(sheet.Name)}",

                        // Optional: make the HTML more presentation‑oriented
                        PresentationPreference = true
                    };

                    // Build output file name
                    string safeSheetName = SanitizeFileName(sheet.Name);
                    string htmlFileName = $"{baseFileName}_{safeSheetName}.html";
                    string htmlFullPath = Path.Combine(outputDirectory, htmlFileName);

                    // Save the active worksheet as HTML
                    workbook.Save(htmlFullPath, htmlOptions);

                    Console.WriteLine($"Worksheet \"{sheet.Name}\" exported to \"{htmlFullPath}\" with TableCssId=\"{htmlOptions.TableCssId}\".");
                }

                Console.WriteLine("All worksheets have been exported successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        private static string SanitizeFileName(string name)
        {
            foreach (char c in Path.GetInvalidFileNameChars())
            {
                name = name.Replace(c, '_');
            }
            return name;
        }

        /// <summary>
        /// Removes characters that are illegal in HTML id attributes.
        /// </summary>
        private static string SanitizeId(string id)
        {
            // HTML id must start with a letter and can contain letters, digits, hyphens, underscores, colons, and periods.
            // Replace any disallowed character with an underscore.
            char[] result = new char[id.Length];
            for (int i = 0; i < id.Length; i++)
            {
                char ch = id[i];
                if (i == 0 && !char.IsLetter(ch))
                {
                    result[i] = '_';
                }
                else if (char.IsLetterOrDigit(ch) || ch == '-' || ch == '_' || ch == ':' || ch == '.')
                {
                    result[i] = ch;
                }
                else
                {
                    result[i] = '_';
                }
            }
            return new string(result);
        }
    }
}
