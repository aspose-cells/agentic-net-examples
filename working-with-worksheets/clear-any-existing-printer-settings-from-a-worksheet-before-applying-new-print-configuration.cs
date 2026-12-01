// Title: Clear existing printer settings from an Excel worksheet before applying new print configuration with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# reset worksheet page setup before printing | How to clear print area and gridlines on an Excel sheet using Aspose.Cells | Remove existing printer configuration from a workbook with Aspose.Cells .NET | Set default print settings for a worksheet in Aspose.Cells C# | Reset page setup properties to defaults in Aspose.Cells for .NET
// Tags: worksheet page setup reset Aspose.Cells | clear print area Aspose.Cells C# | configure paper size orientation Aspose.Cells | set margins and centering Aspose.Cells .NET | apply new print configuration Aspose.Cells | default page setup properties Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace ClearPrinterSettingsDemo
{
    // The example loads or creates a workbook, accesses the first worksheet, clears its PageSetup properties (PrintArea, PrintGridlines, PrintHeadings) to default values, then applies a new print configuration including paper size, orientation, centering, margins, and a defined print area, and finally saves the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            const string inputPath = "input.xlsx";
            const string outputPath = "output.xlsx";

            try
            {
                // Load an existing workbook or create a new one if the file is missing
                Workbook workbook;
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                else
                {
                    workbook = new Workbook();
                    Console.WriteLine("Input file not found. Created a new workbook.");
                }

                // Get the first worksheet
                Worksheet sheet = workbook.Worksheets[0];
                Console.WriteLine($"Working on worksheet: \"{sheet.Name}\".");

                // ------------------------------------------------------------
                // 1. Clear existing printer / page setup settings
                // ------------------------------------------------------------
                // Reset printable area and other print‑related options to defaults
                sheet.PageSetup.PrintArea = null;
                sheet.PageSetup.PrintGridlines = false;
                sheet.PageSetup.PrintHeadings = false;
                // Note: PageSetup.Copies property does not exist; default is a single copy.

                Console.WriteLine("Existing printer settings have been cleared.");

                // ------------------------------------------------------------
                // 2. Apply new print configuration
                // ------------------------------------------------------------
                sheet.PageSetup.PaperSize = PaperSizeType.PaperA4;
                sheet.PageSetup.Orientation = PageOrientationType.Portrait;
                sheet.PageSetup.CenterHorizontally = true;
                sheet.PageSetup.CenterVertically = true;

                // Set margins (in inches)
                sheet.PageSetup.LeftMargin = 0.5;
                sheet.PageSetup.RightMargin = 0.5;
                sheet.PageSetup.TopMargin = 0.75;
                sheet.PageSetup.BottomMargin = 0.75;

                // Define a print area (e.g., cells A1 to D20)
                sheet.PageSetup.PrintArea = "A1:D20";

                // Enable printing of gridlines (optional)
                sheet.PageSetup.PrintGridlines = true;

                Console.WriteLine("New print configuration has been applied.");

                // ------------------------------------------------------------
                // 3. Save the workbook
                // ------------------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
