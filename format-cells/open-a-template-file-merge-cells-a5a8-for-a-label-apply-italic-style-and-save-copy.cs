// Title: Merge cells A5:A8 and apply italic font style in an Excel template with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells merge range A5:A8 and set italic font | How to apply italic style to merged cells in an Excel template using Aspose.Cells .NET | Aspose.Cells example for merging cells and formatting text in a workbook | Save a copy of a template workbook after merging cells with Aspose.Cells C# | Apply StyleFlag to a merged range in Aspose.Cells C# code
// Tags: Aspose.Cells merge cells range C# | Aspose.Cells italic font style application | Aspose.Cells StyleFlag All property usage | Aspose.Cells save workbook as Xlsx | Aspose.Cells load template workbook

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsMergeExample
{
    // Loads a template Excel file, merges cells A5:A8, creates an italic font style, applies it to the merged range using a StyleFlag with All=true, and saves the workbook as a new .xlsx file.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine template and output file paths (allow command‑line overrides).
            string templatePath = args.Length > 0 ? args[0] : "template.xlsx";
            string outputPath   = args.Length > 1 ? args[1] : "output.xlsx";

            try
            {
                // Verify that the template file exists to avoid FileNotFoundException.
                if (!File.Exists(templatePath))
                {
                    Console.Error.WriteLine($"Template file not found: '{templatePath}'.");
                    return;
                }

                // Load the template workbook.
                Workbook workbook = new Workbook(templatePath);

                // Access the first worksheet.
                Worksheet sheet = workbook.Worksheets[0];

                // Create the range A5:A8 and merge the cells.
                Aspose.Cells.Range mergeRange = sheet.Cells.CreateRange("A5:A8");
                mergeRange.Merge();

                // Create an italic style.
                Style italicStyle = workbook.CreateStyle();
                italicStyle.Font.IsItalic = true;

                // Apply the style to the merged range (apply all style attributes).
                StyleFlag flag = new StyleFlag { All = true };
                mergeRange.ApplyStyle(italicStyle, flag);

                // Save the modified workbook.
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Successfully processed '{templatePath}' and saved as '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Report any runtime errors.
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
                Environment.Exit(1);
            }
        }
    }
}
