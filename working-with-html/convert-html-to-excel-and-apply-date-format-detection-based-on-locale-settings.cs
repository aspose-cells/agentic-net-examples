// Title: Convert HTML to Excel and automatically apply locale‑specific date formatting with Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells convert HTML file to XLSX with culture‑aware date parsing | How to detect and format dates from HTML when converting to Excel using Aspose.Cells | Load HTML into an Aspose.Cells workbook and apply locale date style in .NET | Aspose.Cells HTML to Excel conversion with custom CultureInfo for date cells | Command‑line tool for HTML to Excel conversion that respects regional date formats
// Tags: html to xlsx conversion using Aspose.Cells | locale aware date parsing in workbook cells | CultureInfo based date style creation | HtmlLoadOptions for loading HTML into Workbook | C# command line HTML to Excel utility

using System;
using System.Globalization;
using System.IO;
using System.Text;
using Aspose.Cells;

namespace HtmlToExcelWithLocaleDateDetection
{
    // A C# console application that reads an HTML file, loads it into an Aspose.Cells Workbook via HtmlLoadOptions, determines a CultureInfo from an optional locale argument (or the current culture), creates a date style using the locale's short date pattern, scans all cells for string values that can be parsed as dates with that culture, converts matching strings to DateTime values, applies the locale‑specific date style, and saves the result as an Excel file.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 2 || args.Length > 3)
            {
                Console.WriteLine("Usage: HtmlToExcelWithLocaleDateDetection <htmlFilePath> <excelOutputPath> [locale]");
                Console.WriteLine("  <htmlFilePath>   Path to the source HTML file.");
                Console.WriteLine("  <excelOutputPath> Path where the generated Excel file will be saved.");
                Console.WriteLine("  [locale]         Optional locale identifier (e.g., en-US, en-GB). If omitted, the current culture is used.");
                return;
            }

            string htmlPath = args[0];
            string excelPath = args[1];
            string locale = args.Length == 3 ? args[2] : CultureInfo.CurrentCulture.Name;

            if (!File.Exists(htmlPath))
            {
                Console.WriteLine($"Error: HTML file not found at '{htmlPath}'.");
                return;
            }

            try
            {
                // Load the HTML file content
                string htmlContent = File.ReadAllText(htmlPath);

                // Convert HTML to Workbook using Aspose.Cells LoadOptions
                Workbook workbook;
                try
                {
                    byte[] htmlBytes = Encoding.UTF8.GetBytes(htmlContent);
                    using (MemoryStream ms = new MemoryStream(htmlBytes))
                    {
                        HtmlLoadOptions loadOptions = new HtmlLoadOptions();
                        workbook = new Workbook(ms, loadOptions);
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine("Failed to load HTML into workbook:");
                    Console.WriteLine(ex.Message);
                    return;
                }

                // Determine the culture to use for date parsing and formatting
                CultureInfo cultureInfo;
                try
                {
                    cultureInfo = new CultureInfo(locale);
                }
                catch (CultureNotFoundException)
                {
                    Console.WriteLine($"Warning: Locale '{locale}' is not recognized. Falling back to invariant culture.");
                    cultureInfo = CultureInfo.InvariantCulture;
                }

                // Prepare a date style based on the locale's short date pattern
                Style dateStyle = workbook.CreateStyle();
                dateStyle.Custom = cultureInfo.DateTimeFormat.ShortDatePattern;

                // Iterate through all worksheets and cells to detect date strings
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
                            if (cell.Type == CellValueType.IsString)
                            {
                                string text = cell.StringValue.Trim();
                                if (DateTime.TryParse(text, cultureInfo, DateTimeStyles.None, out DateTime parsedDate))
                                {
                                    cell.PutValue(parsedDate);
                                    cell.SetStyle(dateStyle);
                                }
                            }
                        }
                    }
                }

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(excelPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook to the requested output path
                workbook.Save(excelPath);
                Console.WriteLine($"HTML successfully converted to Excel and saved at '{excelPath}'.");
                Console.WriteLine($"Date detection performed using locale '{cultureInfo.Name}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during conversion:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
