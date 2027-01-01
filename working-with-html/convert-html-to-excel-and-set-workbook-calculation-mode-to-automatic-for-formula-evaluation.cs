// Title: Convert an HTML file to Excel (XLSX, CSV, PDF, ODS, XLSB) and enable automatic formula calculation with Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells convert HTML to XLSX and evaluate formulas automatically | How to load an HTML file into a Workbook and set calculation mode to Automatic in Aspose.Cells | Saving HTML as Excel with automatic formula calculation using Aspose.Cells .NET | Determine output format from file extension when converting HTML to Excel with Aspose.Cells | Command‑line utility for HTML to Excel conversion that forces formula calculation in C#
// Tags: load html workbook Aspose.Cells | configure automatic calculation Aspose.Cells | evaluate all formulas Aspose.Cells | save workbook based on extension Aspose.Cells | html to xlsx conversion c# | html to csv conversion Aspose.Cells | cli html to excel converter c#

using System;
using System.IO;
using Aspose.Cells;

namespace HtmlToExcelConverter
{
    // The sample loads an HTML file into an Aspose.Cells Workbook using LoadOptions, sets the workbook's calculation mode to Automatic, forces evaluation of all formulas, selects the appropriate SaveFormat based on the output file extension, creates the target directory if needed, and saves the workbook to XLSX, CSV, PDF, ODS, or XLSB while handling errors and providing console feedback.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Validate arguments
                if (args.Length != 2)
                {
                    Console.WriteLine("Usage: HtmlToExcelConverter <inputHtmlPath> <outputExcelPath>");
                    return;
                }

                string htmlPath = args[0];
                string excelPath = args[1];

                // Verify that the HTML file exists
                if (!File.Exists(htmlPath))
                {
                    Console.WriteLine($"Error: The HTML file \"{htmlPath}\" does not exist.");
                    return;
                }

                // Load the HTML file into a Workbook using LoadOptions.
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Html);
                Workbook workbook = new Workbook(htmlPath, loadOptions);
                Console.WriteLine("HTML file loaded successfully.");

                // Set calculation mode to Automatic so formulas are evaluated.
                workbook.Settings.FormulaSettings.CalculationMode = CalcModeType.Automatic;
                Console.WriteLine("Workbook calculation mode set to Automatic.");

                // Force calculation of all formulas.
                workbook.CalculateFormula();
                Console.WriteLine("All formulas have been calculated.");

                // Determine the appropriate SaveFormat based on the output file extension.
                SaveFormat saveFormat = GetSaveFormatFromExtension(excelPath);
                if (saveFormat == SaveFormat.Unknown)
                {
                    Console.WriteLine("Error: Unsupported output file extension. Supported extensions are .xlsx, .xls, .csv, .pdf, .ods, .xlsb.");
                    return;
                }

                // Ensure the output directory exists.
                string outputDir = Path.GetDirectoryName(excelPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook to the desired format.
                workbook.Save(excelPath, saveFormat);
                Console.WriteLine($"Workbook saved successfully to \"{excelPath}\".");
            }
            catch (Exception ex)
            {
                // Output full exception details to aid debugging.
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.ToString());
            }
        }

        private static SaveFormat GetSaveFormatFromExtension(string filePath)
        {
            string ext = Path.GetExtension(filePath).ToLowerInvariant();

            switch (ext)
            {
                case ".xlsx":
                    return SaveFormat.Xlsx;
                case ".xls":
                    // .xls corresponds to the legacy Excel 97-2003 format.
                    return SaveFormat.Excel97To2003;
                case ".csv":
                    return SaveFormat.Csv;
                case ".pdf":
                    return SaveFormat.Pdf;
                case ".ods":
                    return SaveFormat.Ods;
                case ".xlsb":
                    return SaveFormat.Xlsb;
                default:
                    return SaveFormat.Unknown;
            }
        }
    }
}
