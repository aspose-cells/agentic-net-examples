// Title: Export each worksheet of an Excel workbook to individual HTML files with Aspose.Cells for .NET using a MemoryStream
// Common Searches: C# Aspose.Cells export each worksheet to separate HTML files | How to save Excel worksheets as individual HTML pages with a memory stream in .NET | Aspose.Cells HtmlSaveOptions export active worksheet only to HTML stream | Generate separate HTML files for all sheets in a workbook using Aspose.Cells | C# code to create safe file names for worksheet HTML export with Aspose.Cells
// Tags: export worksheet to HTML Aspose.Cells | HtmlSaveOptions ExportActiveWorksheetOnly | memory stream HTML output Aspose.Cells | sanitize worksheet name for file system | batch export Excel sheets to HTML .NET

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsHtmlExport
{
    // The sample loads an Excel workbook, creates an output folder, and iterates through each worksheet. For every sheet it configures HtmlSaveOptions to export only the active worksheet, writes the HTML to a MemoryStream, sanitizes the sheet name for a safe file name, and saves the stream as a distinct .html file. The active sheet index is updated after each export, resulting in separate HTML files for all worksheets.
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length < 1)
            {
                Console.WriteLine("Error: Input Excel file path is required.");
                Console.WriteLine("Usage: AsposeCellsHtmlExport.exe <inputExcelPath> [outputDirectory]");
                return;
            }

            string inputPath = args[0];
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: The file \"{inputPath}\" does not exist.");
                return;
            }

            string outputDir = args.Length >= 2 ? args[1] : Path.Combine(Path.GetDirectoryName(inputPath) ?? "", "HtmlSheets");
            try
            {
                Directory.CreateDirectory(outputDir);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: Unable to create output directory \"{outputDir}\". {ex.Message}");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                int sheetCount = workbook.Worksheets.Count;

                Console.WriteLine($"Workbook loaded. Contains {sheetCount} worksheet(s).");

                for (int i = 0; i < sheetCount; i++)
                {
                    Worksheet sheet = workbook.Worksheets[i];
                    string sheetName = sheet.Name;

                    // Configure HTML save options to export only the active worksheet
                    HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html)
                    {
                        ExportActiveWorksheetOnly = true,
                        // Optional: keep grid lines, images, etc. Adjust as needed.
                        ExportGridLines = true,
                        ExportImagesAsBase64 = true
                    };

                    // Use a memory stream as the provider
                    using (MemoryStream memoryStream = new MemoryStream())
                    {
                        // Save the active worksheet to the memory stream
                        workbook.Save(memoryStream, htmlOptions);
                        memoryStream.Position = 0; // Reset stream position for reading

                        // Determine output file path
                        string safeSheetName = GetSafeFileName(sheetName);
                        string outputFilePath = Path.Combine(outputDir, $"{safeSheetName}.html");

                        // Write the stream content to the file
                        using (FileStream fileStream = new FileStream(outputFilePath, FileMode.Create, FileAccess.Write))
                        {
                            memoryStream.CopyTo(fileStream);
                        }

                        Console.WriteLine($"Worksheet \"{sheetName}\" exported to \"{outputFilePath}\".");
                    }

                    // After each iteration, set the next worksheet as active for the next export
                    workbook.Worksheets.ActiveSheetIndex = i + 1 < sheetCount ? i + 1 : i;
                }

                Console.WriteLine("All worksheets have been exported successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred during processing: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Generates a file-system safe file name by removing invalid characters.
        /// </summary>
        private static string GetSafeFileName(string name)
        {
            foreach (char c in Path.GetInvalidFileNameChars())
            {
                name = name.Replace(c, '_');
            }
            return name;
        }
    }
}
