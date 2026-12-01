// Title: Export a specific named range from an Excel workbook to a PDF file using Aspose.Cells for .NET
// Common Searches: how to convert a named range in an Excel file to PDF using Aspose.Cells C# | Aspose.Cells set print area to named range before saving as PDF in .NET | C# code to export only the MyRange named range to PDF with Aspose.Cells | using PdfSaveOptions to generate PDF from a specific worksheet range in Aspose.Cells | parse RefersTo property of a named range for PDF export with Aspose.Cells
// Tags: named range PDF export Aspose.Cells | worksheet print area configuration Aspose.Cells | PdfSaveOptions OnePagePerSheet usage | extract range address from RefersTo Aspose.Cells | export specific range to PDF .NET

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace ExportNamedRangeToPdf
{
    // The example loads an Excel workbook, retrieves a named range, extracts its sheet and address from the RefersTo string, sets the worksheet's print area to that range, configures PdfSaveOptions with OnePagePerSheet, and saves the selected area as a PDF file.
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths
            const string inputFile = "input.xlsx";
            const string outputFile = "named_range_output.pdf";
            const string namedRangeName = "MyRange";

            // Verify that the input workbook exists
            if (!File.Exists(inputFile))
            {
                Console.WriteLine($"Input file \"{inputFile}\" was not found.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputFile);

                // Retrieve the named range object
                Name namedRange = workbook.Worksheets.Names[namedRangeName];
                if (namedRange == null)
                {
                    Console.WriteLine($"Named range \"{namedRangeName}\" was not found in the workbook.");
                    return;
                }

                // The RefersTo string includes the sheet name, e.g. "Sheet1!$A$1:$C$10"
                // Extract the range part after the '!' character.
                string refersTo = namedRange.RefersTo;
                int exclPos = refersTo.IndexOf('!');
                if (exclPos == -1 || exclPos == refersTo.Length - 1)
                {
                    Console.WriteLine($"Unable to parse the RefersTo property of the named range: {refersTo}");
                    return;
                }

                string sheetName = refersTo.Substring(0, exclPos);
                string rangeAddress = refersTo.Substring(exclPos + 1).Trim('\'');

                // Get the worksheet that contains the named range
                Worksheet targetSheet = workbook.Worksheets[sheetName];
                if (targetSheet == null)
                {
                    Console.WriteLine($"Worksheet \"{sheetName}\" referenced by the named range does not exist.");
                    return;
                }

                // Set the print area of the target worksheet to the named range
                targetSheet.PageSetup.PrintArea = rangeAddress;

                // Configure PDF save options (OnePagePerSheet keeps each sheet on a separate page)
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = true
                };

                // Save the workbook as PDF using the configured options
                workbook.Save(outputFile, pdfOptions);

                Console.WriteLine($"PDF successfully created: {outputFile}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while exporting the named range to PDF:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
