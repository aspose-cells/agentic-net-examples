// Title: Create a PDF containing only Excel named ranges that include "Total" using Aspose.Cells for .NET
// Common Searches: Aspose.Cells filter named ranges by keyword and export to PDF in C# | How to generate a PDF with only specific defined names from an Excel workbook using .NET | Copy selected named ranges to a new workbook and save as PDF with Aspose.Cells | C# code to export Excel named ranges containing "Total" to PDF | Aspose.Cells create PDF from multiple named ranges dynamically
// Tags: filter defined names by keyword Aspose.Cells | export selected named ranges to PDF C# | copy range to new worksheet Aspose.Cells | preserve column widths and row heights Aspose.Cells | case-insensitive named range selection .NET

using System;
using System.IO;
using Aspose.Cells;
using AsposeRange = Aspose.Cells.Range;

namespace DefinedNamePdfExport
{
    // The example loads an Excel workbook, iterates through all defined names, selects those whose text contains the word "Total" (case‑insensitive), copies each corresponding range—including its column widths and row heights—into a new worksheet named after the range, and then saves the assembled workbook as a PDF using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths (adjust as needed)
            string inputFile = "input.xlsx";
            string outputPdf = "TotalNamedRanges.pdf";

            // Verify input file exists
            if (!File.Exists(inputFile))
            {
                Console.WriteLine($"Error: Input file \"{inputFile}\" does not exist.");
                return;
            }

            try
            {
                // Load the source workbook
                Workbook sourceWb = new Workbook(inputFile);

                // Create a new workbook that will contain only the filtered named ranges
                Workbook pdfWb = new Workbook();
                // Remove the default sheet created by the constructor
                pdfWb.Worksheets.Clear();

                // Iterate over all defined names in the source workbook
                foreach (Name definedName in sourceWb.Worksheets.Names)
                {
                    // Filter names that contain the word "Total" (case‑insensitive)
                    if (definedName.Text.IndexOf("Total", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        // Obtain the range the name refers to
                        AsposeRange srcRange = definedName.GetRange();

                        if (srcRange == null)
                        {
                            Console.WriteLine($"Warning: Defined name \"{definedName.Text}\" does not refer to a valid range.");
                            continue;
                        }

                        // Create a new worksheet in the PDF workbook; use the defined name as the sheet name
                        Worksheet destSheet = pdfWb.Worksheets.Add(definedName.Text);

                        // Copy the source range to the top‑left corner of the destination sheet
                        AsposeRange destRange = destSheet.Cells.CreateRange(0, 0, srcRange.RowCount, srcRange.ColumnCount);
                        srcRange.Copy(destRange);

                        // Adjust column widths to match the source
                        for (int col = 0; col < srcRange.ColumnCount; col++)
                        {
                            double width = srcRange.Worksheet.Cells.GetColumnWidth(srcRange.FirstColumn + col);
                            destSheet.Cells.SetColumnWidth(col, width);
                        }

                        // Copy row heights
                        for (int row = 0; row < srcRange.RowCount; row++)
                        {
                            double height = srcRange.Worksheet.Cells.GetRowHeight(srcRange.FirstRow + row);
                            destSheet.Cells.SetRowHeight(row, height);
                        }

                        Console.WriteLine($"Added named range \"{definedName.Text}\" to PDF workbook.");
                    }
                }

                // If no sheets were added, inform the user and exit
                if (pdfWb.Worksheets.Count == 0)
                {
                    Console.WriteLine("No defined names containing \"Total\" were found. PDF will not be generated.");
                    return;
                }

                // Save the new workbook as PDF
                pdfWb.Save(outputPdf, SaveFormat.Pdf);
                Console.WriteLine($"PDF successfully created: {outputPdf}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
