// Title: Export a named range to a new XLSX workbook while keeping all formatting using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# copy a named range to a separate workbook with original formatting | How to preserve merged cells and styles when exporting a named range with Aspose.Cells | C# code to export a specific named range from one Excel file to another using Aspose.Cells | Save a named range as a new workbook while retaining cell formatting in Aspose.Cells .NET | Export named range to new Excel file without losing formatting Aspose.Cells example
// Tags: named range export Aspose.Cells .NET | copy range with formatting C# | pasteoptions all Aspose.Cells | create workbook from named range C# | preserve merged cells Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace ExportNamedRange
{
    // The example loads a source workbook, retrieves a defined named range, creates a new workbook, and copies the range to the first worksheet using PasteOptions set to copy all content (values, formats, merged cells, etc.). The destination sheet is renamed and the workbook is saved as an XLSX file, preserving the original formatting.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths to the source and destination workbooks.
            string sourceFilePath = "input.xlsx";
            string destinationFilePath = "named_range_export.xlsx";

            // The name of the named range to export.
            string namedRangeName = "MyRange";

            try
            {
                // Verify that the source file exists to avoid FileNotFoundException.
                if (!File.Exists(sourceFilePath))
                {
                    Console.WriteLine($"Error: Source file \"{sourceFilePath}\" does not exist.");
                    return;
                }

                // Load the source workbook.
                Workbook sourceWorkbook = new Workbook(sourceFilePath);

                // Retrieve the named range definition.
                Name namedRange = sourceWorkbook.Worksheets.Names[namedRangeName];
                if (namedRange == null)
                {
                    Console.WriteLine($"Error: Named range \"{namedRangeName}\" was not found in the workbook.");
                    return;
                }

                // Obtain the actual Range object that the name refers to.
                Aspose.Cells.Range sourceRange = namedRange.GetRange();

                // Create a new workbook for the exported range.
                Workbook destinationWorkbook = new Workbook();
                Worksheet destSheet = destinationWorkbook.Worksheets[0];

                // Prepare a destination range with the same size as the source range.
                Aspose.Cells.Range destRange = destSheet.Cells.CreateRange(
                    0, 0, sourceRange.RowCount, sourceRange.ColumnCount);

                // Set paste options to copy values, formats, merged cells, etc.
                PasteOptions pasteOptions = new PasteOptions
                {
                    PasteType = PasteType.All,
                    SkipBlanks = false,
                    Transpose = false
                };

                // Copy the source range to the destination range.
                sourceRange.Copy(destRange, pasteOptions);

                // Optionally rename the destination worksheet.
                destSheet.Name = $"{namedRangeName}_Export";

                // Save the destination workbook.
                destinationWorkbook.Save(destinationFilePath, SaveFormat.Xlsx);

                Console.WriteLine($"Successfully exported named range \"{namedRangeName}\" to \"{destinationFilePath}\".");
            }
            catch (Exception ex)
            {
                // Handle any unexpected errors.
                Console.WriteLine("An error occurred during the export process:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
