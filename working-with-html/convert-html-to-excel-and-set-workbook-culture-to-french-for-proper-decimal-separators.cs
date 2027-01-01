// Title: Convert HTML to Excel (XLSX) with French locale for decimal separators using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells load HTML with French (fr-FR) culture to keep decimal commas | How to set workbook culture to fr-FR when converting HTML to XLSX with Aspose.Cells | Aspose.Cells HtmlLoadOptions CultureInfo example for HTML to Excel conversion in C#
// Tags: HTML to XLSX conversion with Aspose.Cells | HtmlLoadOptions CultureInfo fr-FR | Workbook culture setting for decimal parsing | AutoFit rows and columns after HTML import | French locale handling in Aspose.Cells

using System;
using System.Globalization;
using System.IO;
using Aspose.Cells;

namespace HtmlToExcelConverter
{
    // The C# program loads an HTML file into an Aspose.Cells Workbook using HtmlLoadOptions with a French (fr-FR) CultureInfo, applies the same culture to the workbook settings to ensure correct decimal separators, auto‑fits all rows and columns, and saves the result as an XLSX file while handling missing files and runtime exceptions.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input HTML file path
            string inputHtmlPath;
            if (args.Length > 0 && !string.IsNullOrWhiteSpace(args[0]))
            {
                inputHtmlPath = args[0];
            }
            else
            {
                // Default file name in the executable directory
                inputHtmlPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "sample.html");
            }

            // Verify that the HTML file exists
            if (!File.Exists(inputHtmlPath))
            {
                Console.Error.WriteLine($"Error: The HTML file \"{inputHtmlPath}\" does not exist.");
                return;
            }

            // Determine output Excel file path
            string outputExcelPath = Path.ChangeExtension(inputHtmlPath, ".xlsx");

            try
            {
                // Configure load options with French culture (fr-FR) to ensure proper decimal parsing
                HtmlLoadOptions loadOptions = new HtmlLoadOptions
                {
                    // The CultureInfo property is inherited from LoadOptions
                    CultureInfo = new CultureInfo("fr-FR")
                };

                // Load the HTML file into a workbook using the specified culture
                Workbook workbook = new Workbook(inputHtmlPath, loadOptions);

                // Additionally, enforce French culture on the workbook settings (affects later operations)
                workbook.Settings.CultureInfo = new CultureInfo("fr-FR");

                // Optional: Auto‑fit all rows and columns for better appearance
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    sheet.AutoFitColumns();
                    sheet.AutoFitRows();
                }

                // Save the workbook as an Excel file (XLSX format)
                workbook.Save(outputExcelPath, SaveFormat.Xlsx);

                Console.WriteLine($"Success: HTML file \"{inputHtmlPath}\" has been converted to Excel \"{outputExcelPath}\" using French culture.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during conversion:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
