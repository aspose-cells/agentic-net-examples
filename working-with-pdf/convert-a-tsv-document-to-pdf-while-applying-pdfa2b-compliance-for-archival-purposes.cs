// Title: Convert a TSV file to PDF/A‑2b using Aspose.Cells for .NET (C#) with intermediate XLSX conversion
// Common Searches: how to convert a TSV file to PDF/A-2b with Aspose.Cells in C# | Aspose.Cells C# example for saving workbook as PDF/A-2b | convert tab separated values to PDF/A-2b using Aspose.Cells TextConverter | C# code to embed fonts and set PDF/A-2b compliance when exporting Excel to PDF | remove intermediate XLSX after converting TSV to PDF/A-2b with Aspose.Cells
// Tags: TSV to XLSX conversion using Aspose.Cells TextConverter | Workbook.Save PDF/A-2b with PdfSaveOptions | embed fonts PDF/A compliance Aspose.Cells | one page per sheet PDF export Aspose.Cells | cleanup intermediate files C# Aspose.Cells workflow

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.LowCode;
using Aspose.Cells.Rendering;

namespace TsvToPdfA2b
{
    // The sample checks for an input TSV file, creates one if missing, converts it to an intermediate XLSX workbook via Aspose.Cells.TextConverter, loads the workbook, configures PdfSaveOptions for PDF/A‑2b compliance (including font embedding and one‑page‑per‑sheet), saves the result as a PDF/A‑2b file, and finally deletes the temporary XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            // Define file paths
            string tsvPath = "input.tsv";
            string intermediateXlsxPath = "intermediate.xlsx";
            string pdfOutputPath = "output.pdf";

            try
            {
                // Ensure the TSV file exists; if not, create a sample file
                if (!File.Exists(tsvPath))
                {
                    Console.WriteLine($"TSV file not found at '{tsvPath}'. Creating a sample TSV file.");
                    string[] sampleLines =
                    {
                        "Name\tAge\tCountry",
                        "Alice\t30\tUSA",
                        "Bob\t25\tCanada",
                        "Charlie\t35\tUK"
                    };
                    File.WriteAllLines(tsvPath, sampleLines);
                }

                // Convert TSV to an intermediate XLSX workbook using TextConverter
                Console.WriteLine("Converting TSV to XLSX...");
                TextConverter.Process(tsvPath, intermediateXlsxPath);
                Console.WriteLine($"TSV successfully converted to '{intermediateXlsxPath}'.");

                // Load the workbook
                Workbook workbook = new Workbook(intermediateXlsxPath);

                // Configure PDF save options for PDF/A‑2b compliance
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    Compliance = PdfCompliance.PdfA2b,
                    // Optional: embed all fonts to satisfy PDF/A requirements
                    EmbedStandardWindowsFonts = true,
                    // Optional: set one page per sheet if desired
                    OnePagePerSheet = true
                };

                // Save the workbook as PDF/A‑2b
                Console.WriteLine("Saving workbook as PDF/A‑2b...");
                workbook.Save(pdfOutputPath, pdfOptions);
                Console.WriteLine($"PDF/A‑2b file created at '{pdfOutputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during conversion:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
            finally
            {
                // Clean up the intermediate XLSX file if it exists
                if (File.Exists(intermediateXlsxPath))
                {
                    try
                    {
                        File.Delete(intermediateXlsxPath);
                        Console.WriteLine($"Deleted intermediate file '{intermediateXlsxPath}'.");
                    }
                    catch (Exception cleanupEx)
                    {
                        Console.WriteLine($"Failed to delete intermediate file: {cleanupEx.Message}");
                    }
                }
            }
        }
    }
}
