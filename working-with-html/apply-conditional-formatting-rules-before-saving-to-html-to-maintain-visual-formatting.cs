// Title: Apply conditional formatting to cells B2:B10 and export the worksheet as HTML using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells add red fill conditional formatting for values > 50 before HTML export | How to preserve conditional formatting when saving an Excel worksheet to HTML with Aspose.Cells | Aspose.Cells .NET export only active worksheet to HTML with presentation preference | Set conditional formatting on a specific range and generate HTML output using Aspose.Cells | Apply cell‑value based conditional formatting and save workbook as HTML in C#
// Tags: conditional formatting range Aspose.Cells C# | HTML export presentation preference Aspose.Cells | export active worksheet only Aspose.Cells | red fill style condition greater than 50 Aspose.Cells | save workbook as HTML Aspose.Cells .NET

using System;
using System.IO;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Rendering;

// The example loads an Excel workbook, adds a conditional formatting rule to the B2:B10 range that highlights cells with values greater than 50 using a red solid fill, configures HtmlSaveOptions to keep visual fidelity and export only the active worksheet, and then saves the result as an HTML file.
class Program
{
    static void Main(string[] args)
    {
        // Paths for input and output files
        string baseDir = AppDomain.CurrentDomain.BaseDirectory;
        string inputPath = Path.Combine(baseDir, "input.xlsx");
        string outputPath = Path.Combine(baseDir, "output.html");

        // Verify that the input file exists
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file not found at '{inputPath}'.");
            return;
        }

        try
        {
            // Load the workbook
            Workbook workbook = new Workbook(inputPath);
            Worksheet worksheet = workbook.Worksheets[0];

            // ------------------------------------------------------------
            // 1. Apply Conditional Formatting to range B2:B10
            // ------------------------------------------------------------
            // Define the range (B2:B10)
            CellArea area = new CellArea
            {
                StartRow = 1,   // Row 2 (zero‑based)
                EndRow = 9,     // Row 10
                StartColumn = 1, // Column B
                EndColumn = 1
            };

            // Add a new conditional formatting rule
            int cfIndex = worksheet.ConditionalFormattings.Add();
            // The collection returned is a FormatConditionCollection
            FormatConditionCollection cfCollection = worksheet.ConditionalFormattings[cfIndex];

            // Set the range for the conditional formatting
            cfCollection.AddArea(area);

            // Add a condition: cell value > 50
            int conditionIndex = cfCollection.AddCondition(
                FormatConditionType.CellValue,
                OperatorType.GreaterThan,
                "50",
                null);

            // Create a style (red fill) to apply when the condition is met
            Style style = workbook.CreateStyle();
            style.ForegroundColor = Color.Red;
            style.Pattern = BackgroundType.Solid;

            // Apply the style to the condition
            FormatCondition condition = cfCollection[conditionIndex];
            condition.Style = style;

            // ------------------------------------------------------------
            // 2. Prepare HTML save options
            // ------------------------------------------------------------
            HtmlSaveOptions htmlOptions = new HtmlSaveOptions
            {
                PresentationPreference = true,          // Better visual fidelity
                ExportActiveWorksheetOnly = true        // Export only the active sheet
                // GridLinesVisible property is not available in the current API version
            };

            // ------------------------------------------------------------
            // 3. Save the workbook as HTML
            // ------------------------------------------------------------
            // Ensure the output directory exists
            string outputDir = Path.GetDirectoryName(outputPath);
            if (!Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            workbook.Save(outputPath, htmlOptions);
            Console.WriteLine($"Successfully saved HTML file to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while processing the workbook:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}
