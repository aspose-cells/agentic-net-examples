// Title: Load an HTML file into an Aspose.Cells Workbook and re‑export it with a custom TableCssId using C#
// Common Searches: C# Aspose.Cells load HTML file into a workbook | how to set a custom TableCssId when saving HTML with Aspose.Cells | change the id attribute of the generated <table> in Aspose.Cells HTML export | Aspose.Cells convert HTML to workbook and back with a new table CSS id | save only the active worksheet as HTML using Aspose.Cells C# API
// Tags: Aspose.Cells HTML to Workbook conversion | Aspose.Cells set TableCssId on HTML export | C# HtmlLoadOptions for loading HTML | C# HtmlSaveOptions custom table id | export active worksheet only Aspose.Cells | presentation‑friendly HTML output Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// The example demonstrates a C# console program that validates input arguments, loads an HTML file into an Aspose.Cells Workbook using HtmlLoadOptions, configures HtmlSaveOptions to export only the active worksheet, assigns a custom TableCssId to the generated <table> element, enables presentation‑friendly output, saves the workbook back to HTML, and verifies that the new table id is present in the resulting file.
class Program
{
    static void Main(string[] args)
    {
        try
        {
            // Validate arguments
            if (args.Length < 1)
            {
                Console.WriteLine("Usage: Program.exe <inputHtmlPath> [outputHtmlPath] [newTableCssId]");
                return;
            }

            string inputHtmlPath = args[0];
            if (!File.Exists(inputHtmlPath))
            {
                Console.WriteLine($"Error: Input file '{inputHtmlPath}' does not exist.");
                return;
            }

            // Optional output path
            string outputHtmlPath = args.Length >= 2
                ? args[1]
                : Path.Combine(
                    Path.GetDirectoryName(inputHtmlPath) ?? Environment.CurrentDirectory,
                    "output.html");

            // Ensure output directory exists
            string outputDir = Path.GetDirectoryName(outputHtmlPath);
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            // Optional TableCssId
            string newTableCssId = args.Length >= 3 ? args[2] : "customTableId";

            // -----------------------------------------------------------------
            // 1. Load the HTML file into a Workbook
            // -----------------------------------------------------------------
            Console.WriteLine($"Loading HTML file '{inputHtmlPath}' into workbook...");
            HtmlLoadOptions loadOptions = new HtmlLoadOptions();
            Workbook workbook = new Workbook(inputHtmlPath, loadOptions);
            Console.WriteLine("HTML loaded successfully.");

            // -----------------------------------------------------------------
            // 2. Prepare HTML save options with a new TableCssId
            // -----------------------------------------------------------------
            HtmlSaveOptions saveOptions = new HtmlSaveOptions
            {
                // Export only the active worksheet (optional)
                ExportActiveWorksheetOnly = true,

                // Apply a new CSS id to the generated <table> element(s)
                TableCssId = newTableCssId,

                // Make the output more presentation‑friendly
                PresentationPreference = true
            };

            // -----------------------------------------------------------------
            // 3. Save the workbook back to HTML using the new options
            // -----------------------------------------------------------------
            Console.WriteLine($"Saving workbook to HTML file '{outputHtmlPath}' with TableCssId='{newTableCssId}'...");
            workbook.Save(outputHtmlPath, saveOptions);
            Console.WriteLine("Save completed successfully.");

            // -----------------------------------------------------------------
            // 4. Verify that the TableCssId was applied (simple text check)
            // -----------------------------------------------------------------
            if (File.Exists(outputHtmlPath))
            {
                string htmlContent = File.ReadAllText(outputHtmlPath);
                if (htmlContent.Contains($"id=\"{newTableCssId}\""))
                {
                    Console.WriteLine($"Verification passed: Table element contains id=\"{newTableCssId}\".");
                }
                else
                {
                    Console.WriteLine($"Warning: Table element does not contain the expected id=\"{newTableCssId}\".");
                }
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine("An unexpected error occurred:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}
