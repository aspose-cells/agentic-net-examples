// Title: How to clone page setup from a template worksheet to a new sheet using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# copy page setup from one worksheet to another | clone print area and margins of an Excel sheet with Aspose.Cells .NET | duplicate worksheet header and footer settings programmatically using Aspose.Cells | transfer page orientation and paper size to a new worksheet in C# | apply template worksheet page setup to a newly created sheet with Aspose.Cells | copy worksheet print options like gridlines and headings using Aspose.Cells API
// Tags: clone worksheet page setup Aspose.Cells | replicate worksheet print settings Aspose.Cells C# | duplicate header footer configuration Aspose.Cells | transfer orientation paper size Aspose.Cells .NET | apply template page setup new sheet Aspose.Cells | Aspose.Cells page setup copy example

using System;
using Aspose.Cells;

namespace ClonePageSetupDemo
{
    // The example loads a template workbook, extracts the PageSetup of its first worksheet, creates a new workbook with a new sheet, and copies all page‑setup properties—including print area, title rows/columns, orientation, paper size, zoom, margins, headers, footers, print options, and centering—into the new sheet before saving the result as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the template workbook that contains the source worksheet.
            // Ensure this file exists in the same directory as the executable or provide a full path.
            const string templatePath = "TemplateWorkbook.xlsx";

            // Path where the resulting workbook will be saved.
            const string outputPath = "ClonedPageSetupWorkbook.xlsx";

            try
            {
                // Load the template workbook.
                Workbook templateWorkbook = new Workbook(templatePath);

                // Assume the worksheet we want to copy the page setup from is the first sheet.
                Worksheet sourceSheet = templateWorkbook.Worksheets[0];
                PageSetup sourcePageSetup = sourceSheet.PageSetup;

                // Create a new workbook (or you could add a sheet to the same workbook).
                Workbook resultWorkbook = new Workbook();

                // Add a new worksheet to the result workbook.
                int newSheetIndex = resultWorkbook.Worksheets.Add();
                Worksheet targetSheet = resultWorkbook.Worksheets[newSheetIndex];
                targetSheet.Name = "ClonedPageSetupSheet";

                // Get the PageSetup object of the target sheet.
                PageSetup targetPageSetup = targetSheet.PageSetup;

                // ---- Clone the page setup properties ----
                // Basic print settings
                targetPageSetup.PrintArea = sourcePageSetup.PrintArea;
                targetPageSetup.PrintTitleRows = sourcePageSetup.PrintTitleRows;
                targetPageSetup.PrintTitleColumns = sourcePageSetup.PrintTitleColumns;

                // Orientation and paper size
                targetPageSetup.Orientation = sourcePageSetup.Orientation;
                targetPageSetup.PaperSize = sourcePageSetup.PaperSize;

                // Scaling / zoom
                targetPageSetup.Zoom = sourcePageSetup.Zoom;
                targetPageSetup.FitToPagesTall = sourcePageSetup.FitToPagesTall;
                targetPageSetup.FitToPagesWide = sourcePageSetup.FitToPagesWide;

                // Margins (in inches)
                targetPageSetup.LeftMargin = sourcePageSetup.LeftMargin;
                targetPageSetup.RightMargin = sourcePageSetup.RightMargin;
                targetPageSetup.TopMargin = sourcePageSetup.TopMargin;
                targetPageSetup.BottomMargin = sourcePageSetup.BottomMargin;
                targetPageSetup.HeaderMargin = sourcePageSetup.HeaderMargin;
                targetPageSetup.FooterMargin = sourcePageSetup.FooterMargin;

                // Header and footer text
                targetPageSetup.SetHeader(0, sourcePageSetup.GetHeader(0));
                targetPageSetup.SetHeader(1, sourcePageSetup.GetHeader(1));
                targetPageSetup.SetHeader(2, sourcePageSetup.GetHeader(2));

                targetPageSetup.SetFooter(0, sourcePageSetup.GetFooter(0));
                targetPageSetup.SetFooter(1, sourcePageSetup.GetFooter(1));
                targetPageSetup.SetFooter(2, sourcePageSetup.GetFooter(2));

                // Print options
                targetPageSetup.PrintGridlines = sourcePageSetup.PrintGridlines;
                targetPageSetup.PrintHeadings = sourcePageSetup.PrintHeadings;
                targetPageSetup.PrintComments = sourcePageSetup.PrintComments;
                targetPageSetup.PrintQuality = sourcePageSetup.PrintQuality;

                // Centering options
                targetPageSetup.CenterHorizontally = sourcePageSetup.CenterHorizontally;
                targetPageSetup.CenterVertically = sourcePageSetup.CenterVertically;

                // Any other properties you need can be added here following the same pattern.

                // Save the result workbook.
                resultWorkbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Page setup cloned successfully from '{sourceSheet.Name}' to '{targetSheet.Name}'.");
                Console.WriteLine($"Result workbook saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while cloning the page setup:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
