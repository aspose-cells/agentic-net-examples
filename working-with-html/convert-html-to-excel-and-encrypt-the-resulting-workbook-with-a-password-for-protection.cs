// Title: Convert HTML to a password‑protected XLSX workbook using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# convert HTML file to XLSX and apply workbook password | How to load an HTML document into a Workbook and encrypt the Excel output in .NET | C# command‑line tool for HTML to Excel conversion with password protection | Set password for Excel file generated from HTML using Aspose.Cells | Encrypt XLSX file after converting HTML with Aspose.Cells in a console app
// Tags: HTML to XLSX conversion Aspose.Cells | Workbook.Settings.Password encryption | Aspose.Cells HtmlLoadOptions usage | Password‑protected Excel file generation C# | Save encrypted workbook as Xlsx format | Console application HTML to Excel conversion

using System;
using System.IO;
using Aspose.Cells;

namespace HtmlToExcelEncryptor
{
    // A C# console program that validates command‑line arguments, loads an HTML file into an Aspose.Cells Workbook via HtmlLoadOptions, assigns a user‑provided password to workbook.Settings.Password, ensures the output directory exists, and saves the workbook as an encrypted XLSX file, with comprehensive error handling.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args == null || args.Length < 3)
            {
                Console.WriteLine("Usage: HtmlToExcelEncryptor <inputHtmlPath> <outputExcelPath> <password>");
                Console.WriteLine(@"Example: HtmlToExcelEncryptor ""C:\input.html"" ""C:\output.xlsx"" ""Secret123""");
                return;
            }

            string inputHtmlPath = args[0];
            string outputExcelPath = args[1];
            string password = args[2];

            try
            {
                // Verify that the input HTML file exists
                if (!File.Exists(inputHtmlPath))
                {
                    Console.WriteLine($"Error: The input HTML file does not exist: {inputHtmlPath}");
                    return;
                }

                // Load the HTML file into a Workbook using HtmlLoadOptions
                HtmlLoadOptions loadOptions = new HtmlLoadOptions();
                Workbook workbook = new Workbook(inputHtmlPath, loadOptions);
                Console.WriteLine("HTML file successfully loaded into workbook.");

                // Set password for workbook encryption
                workbook.Settings.Password = password;

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputExcelPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook as an encrypted XLSX file
                workbook.Save(outputExcelPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved and encrypted successfully at: {outputExcelPath}");
            }
            catch (Exception ex)
            {
                // Output any unexpected errors
                Console.WriteLine("An error occurred during conversion or encryption:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
