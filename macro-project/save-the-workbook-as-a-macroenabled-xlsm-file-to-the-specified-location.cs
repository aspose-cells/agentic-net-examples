// Title: Save an Aspose.Cells workbook as a macro‑enabled XLSM file to a specific folder using C#
// Common Searches: C# Aspose.Cells save workbook as macro enabled XLSM to user specified path | Aspose.Cells Workbook.Save with SaveFormat.Xlsm and custom output directory | How to create and export an XLSM file in a .NET console app using Aspose.Cells | Saving a macro enabled Excel file with Aspose.Cells using a command line argument | Ensure target directory exists before calling Workbook.Save Xlsm in C#
// Tags: Aspose.Cells Workbook.Save Xlsm | macro enabled XLSM export C# | specify output path Aspose.Cells | create XLSM file Aspose.Cells | ensure directory exists before saving workbook

using System;
using System.IO;
using Aspose.Cells;

namespace SaveWorkbookAsXlsm
{
    // The example reads an optional command‑line argument for the output path, creates a new Workbook, fills a worksheet with sample data, creates the target directory if needed, and saves the file as a macro‑enabled XLSM using Workbook.Save with SaveFormat.Xlsm.
    class Program
    {
        /// <param name="args">
        /// Optional command‑line argument specifying the full path where the XLSM file will be saved.
        /// If omitted, the file will be saved to the current directory with the name "SampleWorkbook.xlsm".
        /// </param>
        static void Main(string[] args)
        {
            // Determine the output file path.
            string outputPath;
            if (args.Length > 0 && !string.IsNullOrWhiteSpace(args[0]))
            {
                outputPath = args[0];
            }
            else
            {
                // Default to the executable's directory.
                string exeDirectory = AppDomain.CurrentDomain.BaseDirectory;
                outputPath = Path.Combine(exeDirectory, "SampleWorkbook.xlsm");
            }

            try
            {
                // Ensure the directory exists.
                string directory = Path.GetDirectoryName(outputPath);
                if (!Directory.Exists(directory))
                {
                    Directory.CreateDirectory(directory);
                }

                // Create a new workbook.
                using (Workbook workbook = new Workbook())
                {
                    // Access the default worksheet.
                    Worksheet sheet = workbook.Worksheets[0];
                    sheet.Name = "Data";

                    // Populate some sample data.
                    sheet.Cells["A1"].PutValue("Product");
                    sheet.Cells["B1"].PutValue("Quantity");
                    sheet.Cells["A2"].PutValue("Apples");
                    sheet.Cells["B2"].PutValue(120);
                    sheet.Cells["A3"].PutValue("Bananas");
                    sheet.Cells["B3"].PutValue(85);
                    sheet.Cells["A4"].PutValue("Cherries");
                    sheet.Cells["B4"].PutValue(45);

                    // Optionally, add a simple VBA macro (as a string) to demonstrate macro support.
                    // Note: Adding a real macro requires a VBA project; here we just illustrate the API usage.
                    // If you have an existing .vba file, you could load it via workbook.VbaProject.
                    // For this example we skip actual macro content.

                    // Save the workbook as a macro‑enabled XLSM file.
                    workbook.Save(outputPath, SaveFormat.Xlsm);
                }

                Console.WriteLine($"Workbook successfully saved as XLSM to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while saving the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
                Environment.ExitCode = 1;
            }
        }
    }
}
