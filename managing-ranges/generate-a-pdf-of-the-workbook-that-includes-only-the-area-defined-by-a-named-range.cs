// Title: Export a specific named range from an Excel workbook to a PDF file with Aspose.Cells for .NET (C#)
// Common Searches: how to convert a named range in an Excel file to PDF using Aspose.Cells C# | Aspose.Cells set print area to a defined name and save as PDF | C# code to export only the cells of a named range to a PDF document | Aspose.Cells .NET export worksheet area defined by a name to PDF | save Excel named range as PDF with Aspose.Cells without including other sheets
// Tags: aspocells export specific range as pdf | c# set printarea from named range | aspocells save workbook pdf selected cells | retrieve named range address aspocells | clear print titles aspocells pdf export | c# workbook pdf conversion limited to range

using System;
using System.IO;
using Aspose.Cells;

namespace ExportNamedRangeToPdf
{
    // The example loads an Excel workbook, locates a named range, extracts its sheet and address, assigns that address to the worksheet's PrintArea, clears any PrintTitle settings, and then saves the workbook as a PDF so that only the defined named range appears in the output.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths to the input workbook and the output PDF file.
            // Adjust these paths as needed for your environment.
            string inputWorkbookPath = "input.xlsx";
            string outputPdfPath = "output.pdf";

            // The name of the defined named range that should be exported.
            // Ensure that this named range exists in the workbook.
            string namedRangeName = "MyRange";

            // Verify that the input file exists to avoid FileNotFoundException.
            if (!File.Exists(inputWorkbookPath))
            {
                Console.WriteLine($"Input workbook not found: '{inputWorkbookPath}'.");
                return;
            }

            // Load the workbook from the specified file.
            Workbook workbook;
            try
            {
                workbook = new Workbook(inputWorkbookPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook '{inputWorkbookPath}'. Exception: {ex.Message}");
                return;
            }

            // Retrieve the named range definition.
            Name namedRange = null;
            try
            {
                // Use the indexer to get the named range; returns null if not found.
                namedRange = workbook.Worksheets.Names[namedRangeName];
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error while accessing named ranges: {ex.Message}");
                return;
            }

            if (namedRange == null)
            {
                Console.WriteLine($"Named range '{namedRangeName}' was not found in the workbook.");
                return;
            }

            // The RefersTo property contains a string like "Sheet1!$A$1:$C$10" (may start with '=').
            string refersTo = namedRange.RefersTo.TrimStart('=');
            string sheetName = string.Empty;
            string address = string.Empty;

            int exclPos = refersTo.IndexOf('!');
            if (exclPos >= 0 && exclPos < refersTo.Length - 1)
            {
                sheetName = refersTo.Substring(0, exclPos).Trim('\'');
                address = refersTo.Substring(exclPos + 1);
            }
            else
            {
                // If no sheet name is specified, use the first worksheet.
                sheetName = workbook.Worksheets[0].Name;
                address = refersTo;
            }

            // Get the worksheet that owns the named range.
            Worksheet targetWorksheet = null;
            try
            {
                targetWorksheet = workbook.Worksheets[sheetName];
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error while retrieving worksheet '{sheetName}': {ex.Message}");
                return;
            }

            if (targetWorksheet == null)
            {
                Console.WriteLine($"Worksheet '{sheetName}' referenced by the named range was not found.");
                return;
            }

            // Set the print area of the target worksheet to the named range address.
            targetWorksheet.PageSetup.PrintArea = address;

            // Clear any existing print titles that might affect pagination.
            targetWorksheet.PageSetup.PrintTitleRows = string.Empty;
            targetWorksheet.PageSetup.PrintTitleColumns = string.Empty;

            // Save the workbook as PDF. The PDF will contain only the defined print area.
            try
            {
                workbook.Save(outputPdfPath, SaveFormat.Pdf);
                Console.WriteLine($"PDF successfully saved to '{outputPdfPath}'.");
                Console.WriteLine($"Exported area: Sheet '{targetWorksheet.Name}'!{address}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save PDF. Exception: {ex.Message}");
            }
        }
    }
}
