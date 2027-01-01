// Title: Combine multiple Excel files into a single XLSX workbook with optional PDF export using Aspose.Cells for .NET
// Common Searches: C# command line program to merge several .xlsx files into one workbook with Aspose.Cells | How to copy worksheets from multiple workbooks and save as a single XLSX using Aspose.Cells .NET | Aspose.Cells merge Excel workbooks and generate PDF report from merged file in C# | Save merged workbook as PDF with one page per sheet using Aspose.Cells PdfSaveOptions | Combine Excel files and export to PDF using Aspose.Cells command line arguments
// Tags: combine multiple Excel workbooks Aspose.Cells | save workbook as xlsx Aspose.Cells | export merged workbook to pdf Aspose.Cells | PdfSaveOptions OnePagePerSheet | command line Excel merging C#

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace MergedWorkbookExport
{
    // A C# console utility reads Excel file paths from the command line, loads each workbook, copies all worksheets into a new empty workbook, saves the combined result as 'MergedOutput.xlsx', and when the '--pdf' flag is present, also creates 'MergedOutput.pdf' using PdfSaveOptions with OnePagePerSheet and PDF/A‑1b compliance, disposing all resources after processing.
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: MergedWorkbookExport <excelFile1> <excelFile2> ... [--pdf]");
                return;
            }

            // Determine if PDF export is requested
            bool exportPdf = false;
            List<string> excelFiles = new List<string>();
            foreach (string arg in args)
            {
                if (arg.Equals("--pdf", StringComparison.OrdinalIgnoreCase))
                {
                    exportPdf = true;
                }
                else
                {
                    excelFiles.Add(arg);
                }
            }

            if (excelFiles.Count == 0)
            {
                Console.WriteLine("Error: No Excel files specified for merging.");
                return;
            }

            // Validate input files
            foreach (string file in excelFiles)
            {
                if (!File.Exists(file))
                {
                    Console.WriteLine($"Error: File not found - {file}");
                    return;
                }
            }

            // Create the destination workbook (empty)
            Workbook mergedWorkbook = new Workbook();

            // Remove the default empty worksheet that Aspose creates
            if (mergedWorkbook.Worksheets.Count > 0)
            {
                mergedWorkbook.Worksheets.Clear();
            }

            try
            {
                // Iterate over each source workbook and copy its worksheets
                foreach (string sourcePath in excelFiles)
                {
                    Console.WriteLine($"Loading workbook: {sourcePath}");
                    Workbook sourceWorkbook = null;
                    try
                    {
                        sourceWorkbook = new Workbook(sourcePath);

                        foreach (Worksheet srcSheet in sourceWorkbook.Worksheets)
                        {
                            // Add a copy of the source worksheet to the merged workbook
                            mergedWorkbook.Worksheets.AddCopy(srcSheet.Name);
                            Console.WriteLine($"  Copied sheet: {srcSheet.Name}");
                        }
                    }
                    catch (Exception loadEx)
                    {
                        Console.WriteLine($"Failed to load or process workbook '{sourcePath}': {loadEx.Message}");
                    }
                    finally
                    {
                        sourceWorkbook?.Dispose();
                    }
                }

                // Define output file names
                string outputXlsx = "MergedOutput.xlsx";
                string outputPdf = "MergedOutput.pdf";

                // Save as XLSX
                Console.WriteLine($"Saving merged workbook to XLSX: {outputXlsx}");
                mergedWorkbook.Save(outputXlsx, SaveFormat.Xlsx);
                Console.WriteLine("XLSX file saved successfully.");

                // Optionally save as PDF
                if (exportPdf)
                {
                    Console.WriteLine($"Saving merged workbook to PDF: {outputPdf}");
                    PdfSaveOptions pdfOptions = new PdfSaveOptions
                    {
                        OnePagePerSheet = true,
                        Compliance = PdfCompliance.PdfA1b // Example compliance; adjust as needed
                    };
                    mergedWorkbook.Save(outputPdf, pdfOptions);
                    Console.WriteLine("PDF file saved successfully.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred during processing: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
            finally
            {
                // Ensure the merged workbook is disposed
                mergedWorkbook?.Dispose();
            }
        }
    }
}
