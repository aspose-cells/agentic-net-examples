// Title: Generate a PDF that includes only named ranges containing "Total" using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells filter defined names by keyword and export to PDF | How to copy specific named ranges to a new workbook and save as PDF with Aspose.Cells | Aspose.Cells create PDF from selected named ranges that contain 'Total' | Export only named ranges with a certain text to PDF using Aspose.Cells .NET | C# code example for generating PDF from filtered defined names in Excel
// Tags: defined name keyword filtering Aspose.Cells | named range extraction to new worksheet C# | Aspose.Cells PDF export with PdfSaveOptions | one page per sheet PDF compliance Aspose.Cells | copy range between worksheets Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace DefinedNamePdfExport
{
    // The sample loads an Excel workbook, iterates through its defined names, selects those whose name includes the word "Total" (case‑insensitive), copies each corresponding range into a newly created worksheet named after the defined name, and then saves the assembled workbook as a PDF using PdfSaveOptions with one page per sheet and PDF/A‑1b compliance.
    class Program
    {
        static void Main(string[] args)
        {
            // Input workbook path – can be passed as a command‑line argument.
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            // Output PDF path.
            string outputPdfPath = "FilteredNames.pdf";

            try
            {
                // Verify that the input file exists.
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Input file not found: {inputPath}");
                    return;
                }

                // Load the source workbook.
                Workbook sourceWb = new Workbook(inputPath);

                // Get the collection of defined names in the workbook.
                NameCollection definedNames = sourceWb.Worksheets.Names;

                // Create a new empty workbook that will contain only the filtered ranges.
                Workbook resultWb = new Workbook();
                // Remove the default sheet that comes with a new workbook.
                resultWb.Worksheets.Clear();

                int addedSheets = 0;

                foreach (Name definedName in definedNames)
                {
                    // Filter names that contain the word "Total" (case‑insensitive).
                    if (!string.IsNullOrEmpty(definedName.Text) &&
                        definedName.Text.IndexOf("Total", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        // Get the range that the defined name refers to.
                        Aspose.Cells.Range srcRange = definedName.GetRange();

                        if (srcRange == null)
                            continue; // Skip if the name does not refer to a range.

                        // Add a new worksheet to the result workbook – name it after the defined name.
                        Worksheet destSheet = resultWb.Worksheets.Add(definedName.Text);

                        try
                        {
                            // Create a destination range at the top‑left corner of the new sheet.
                            Aspose.Cells.Range destRange = destSheet.Cells.CreateRange(
                                0, 0, srcRange.RowCount, srcRange.ColumnCount);

                            // Copy the source range to the destination range using paste options.
                            PasteOptions pasteOptions = new PasteOptions();
                            srcRange.Copy(destRange, pasteOptions);
                        }
                        catch (Exception copyEx)
                        {
                            Console.WriteLine($"Failed to copy range for defined name '{definedName.Text}': {copyEx.Message}");
                            continue;
                        }

                        addedSheets++;
                    }
                }

                if (addedSheets == 0)
                {
                    Console.WriteLine("No defined names containing \"Total\" were found. PDF will not be created.");
                    return;
                }

                // Prepare PDF save options (customize as needed).
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = true,
                    Compliance = PdfCompliance.PdfA1b
                };

                // Save the result workbook as PDF using the options.
                resultWb.Save(outputPdfPath, pdfOptions);

                Console.WriteLine($"PDF generated successfully: {outputPdfPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
