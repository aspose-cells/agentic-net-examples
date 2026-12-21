// Title: How to set the default workbook font to Arial 10 and apply it to all cells using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set default workbook font to Arial 10 | Apply a single font style to every cell in an existing Excel workbook with Aspose.Cells | C# code to change Workbook.DefaultStyle font and propagate to all worksheets using Aspose.Cells | How to use StyleFlag to apply only font changes across all sheets in Aspose.Cells | Set default font for new and existing cells in XLSX using Aspose.Cells .NET
// Tags: Workbook.DefaultStyle font Aspose.Cells | apply font to all cells StyleFlag C# | default Arial 10 font Excel Aspose.Cells | propagate default style across worksheets Aspose.Cells | C# set workbook default font Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace SetDefaultFontDemo
{
    // The example loads an existing workbook or creates a new one, changes the workbook's DefaultStyle font to Arial size 10, and uses a StyleFlag to apply only the font change to every cell in all worksheets. Sample data is added and the workbook is saved as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths
            string inputPath = args.Length > 0 ? args[0] : null;
            string outputPath = args.Length > 1 ? args[1] : "WorkbookWithDefaultFont.xlsx";

            Workbook workbook = null;

            try
            {
                if (!string.IsNullOrEmpty(inputPath) && File.Exists(inputPath))
                {
                    // Load existing workbook
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                else
                {
                    // Create a new workbook if no valid input file is provided
                    workbook = new Workbook();
                    Console.WriteLine("Created a new workbook.");
                }

                // -----------------------------------------------------------------
                // 1. Set the workbook's default font to Arial, size 10
                // -----------------------------------------------------------------
                Style defaultStyle = workbook.DefaultStyle;
                defaultStyle.Font.Name = "Arial";
                defaultStyle.Font.Size = 10;
                workbook.DefaultStyle = defaultStyle; // Apply modified style as default

                // -----------------------------------------------------------------
                // 2. Apply the default style (font only) to all existing cells
                // -----------------------------------------------------------------
                StyleFlag fontFlag = new StyleFlag { Font = true };

                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    sheet.Cells.ApplyStyle(defaultStyle, fontFlag);
                }

                // -----------------------------------------------------------------
                // (Optional) Add some sample data to demonstrate the applied font
                // -----------------------------------------------------------------
                Worksheet firstSheet = workbook.Worksheets[0];
                firstSheet.Name = "Demo";
                firstSheet.Cells["A1"].PutValue("This text uses the default Arial 10 font.");
                firstSheet.Cells["A2"].PutValue("Another cell with the same default style.");

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\" with default font Arial, size 10.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
