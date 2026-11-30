// Title: Extract and version‑control Excel workbook theme XML using Aspose.Cells for .NET
// Common Searches: C# extract theme XML from an .xlsx file with Aspose.Cells | save Excel theme definition as XML file for versioning using Aspose.Cells | fallback to SpreadsheetML2003 to get <theme> element in Aspose.Cells | store extracted workbook theme XML in timestamped files with C# | how to parse Excel theme XML from saved SpreadsheetML using Aspose.Cells
// Tags: Aspose.Cells theme XML extraction | SpreadsheetML2003 fallback for theme retrieval | C# timestamped XML file storage | Excel workbook theme versioning | Aspose.Cells workbook theme parsing

using System;
using System.IO;
using Aspose.Cells;

namespace ThemeExtractor
{
    // The C# program loads an Excel workbook with Aspose.Cells, uses a SpreadsheetML2003 fallback to locate the <theme> element, extracts the theme XML, and writes it to a uniquely timestamped file in an 'ExtractedThemes' folder for easy version control.
    class Program
    {
        // Folder to store extracted theme XML files
        private const string ThemeStorageFolder = "ExtractedThemes";

        static void Main(string[] args)
        {
            try
            {
                // Validate input arguments
                if (args.Length == 0)
                {
                    Console.WriteLine("Usage: ThemeExtractor <ExcelFilePath>");
                    return;
                }

                string excelPath = args[0];

                if (!File.Exists(excelPath))
                {
                    Console.WriteLine($"Error: File not found - {excelPath}");
                    return;
                }

                // Load the workbook
                Workbook workbook = new Workbook(excelPath);

                // Extract the theme XML representation
                string themeXml = ExtractThemeXml(workbook);

                if (string.IsNullOrEmpty(themeXml))
                {
                    Console.WriteLine("Warning: No theme information found in the workbook.");
                    return;
                }

                // Store the theme XML in a simple file‑based “database”
                StoreThemeInFile(Path.GetFileName(excelPath), themeXml);

                Console.WriteLine("Theme XML extracted and stored successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <param name="workbook">The loaded Aspose.Cells workbook.</param>
        /// <returns>XML string of the theme, or null if not available.</returns>
        private static string ExtractThemeXml(Workbook workbook)
        {
            // Direct Theme extraction is not supported via a ToXml method.
            // Use fallback: save as SpreadsheetML (Excel 2003 XML) and parse the <theme> element.

            try
            {
                using (MemoryStream ms = new MemoryStream())
                {
                    SpreadsheetML2003SaveOptions saveOptions = new SpreadsheetML2003SaveOptions
                    {
                        ExportColumnIndexOfCell = true,
                        IsIndentedFormatting = true
                    };

                    workbook.Save(ms, saveOptions);
                    ms.Position = 0;

                    using (StreamReader reader = new StreamReader(ms))
                    {
                        string fullXml = reader.ReadToEnd();
                        int startIdx = fullXml.IndexOf("<theme", StringComparison.OrdinalIgnoreCase);
                        if (startIdx >= 0)
                        {
                            int endIdx = fullXml.IndexOf("</theme>", startIdx, StringComparison.OrdinalIgnoreCase);
                            if (endIdx > startIdx)
                            {
                                endIdx += "</theme>".Length;
                                return fullXml.Substring(startIdx, endIdx - startIdx);
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Fallback extraction failed: {ex.Message}");
            }

            // If extraction fails, return null
            return null;
        }

        /// <summary>
        /// Stores the extracted theme XML into a file.
        /// </summary>
        /// <param name="workbookName">Name of the workbook file.</param>
        /// <param name="themeXml">XML string of the theme.</param>
        private static void StoreThemeInFile(string workbookName, string themeXml)
        {
            try
            {
                // Ensure the storage folder exists
                if (!Directory.Exists(ThemeStorageFolder))
                {
                    Directory.CreateDirectory(ThemeStorageFolder);
                }

                // Build a unique file name using workbook name and timestamp
                string safeWorkbookName = Path.GetFileNameWithoutExtension(workbookName);
                string timestamp = DateTime.UtcNow.ToString("yyyyMMdd_HHmmssfff");
                string fileName = $"{safeWorkbookName}_{timestamp}.xml";
                string filePath = Path.Combine(ThemeStorageFolder, fileName);

                // Write the XML content to the file
                File.WriteAllText(filePath, themeXml);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to store theme XML in file: {ex.Message}");
                throw;
            }
        }
    }
}
