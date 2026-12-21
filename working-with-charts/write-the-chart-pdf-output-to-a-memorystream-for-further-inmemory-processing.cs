// Title: Export an Aspose.Cells column chart to a PDF stored in a MemoryStream using C#
// Common Searches: C# Aspose.Cells export chart to PDF without creating a file | How to save workbook chart as PDF in memory with Aspose.Cells | Generate PDF byte array from Aspose.Cells chart using MemoryStream | Aspose.Cells PdfSaveOptions OnePagePerSheet example in C# | Convert Aspose.Cells chart to PDF stream for further processing
// Tags: Aspose.Cells chart to PDF MemoryStream | PdfSaveOptions OnePagePerSheet C# | Export column chart as PDF Aspose.Cells | In‑memory PDF generation Aspose.Cells | Workbook.Save to stream Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;          // Required for Chart and ChartType
using Aspose.Cells.Rendering;

namespace AsposeCellsChartPdfToMemory
{
    // The example creates a workbook, fills it with sample data, adds a column chart, and then saves the workbook as a PDF directly into a MemoryStream using PdfSaveOptions with OnePagePerSheet enabled. The stream is reset, the PDF bytes are extracted for in‑memory use, and optionally written to disk for verification.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and populate it with sample data.
                using (Workbook workbook = new Workbook())
                {
                    Worksheet sheet = workbook.Worksheets[0];

                    // Header
                    sheet.Cells["A1"].PutValue("Category");
                    sheet.Cells["B1"].PutValue("Value");

                    // Sample data
                    string[] categories = { "Jan", "Feb", "Mar", "Apr", "May" };
                    double[] values = { 120.5, 150.0, 130.75, 170.25, 160.0 };

                    for (int i = 0; i < categories.Length; i++)
                    {
                        sheet.Cells[i + 2, 0].PutValue(categories[i]); // Column A
                        sheet.Cells[i + 2, 1].PutValue(values[i]);    // Column B
                    }

                    // 2. Add a column chart that uses the data.
                    int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 15, 5);
                    Chart chart = sheet.Charts[chartIndex];
                    chart.Title.Text = "Monthly Sales";
                    chart.NSeries.Add("B2:B6", true);
                    chart.NSeries.CategoryData = "A2:A6";

                    // 3. Save the workbook as PDF into a MemoryStream.
                    using (MemoryStream pdfStream = new MemoryStream())
                    {
                        PdfSaveOptions pdfOptions = new PdfSaveOptions
                        {
                            OnePagePerSheet = true
                        };

                        workbook.Save(pdfStream, pdfOptions);
                        pdfStream.Position = 0; // Reset for reading.

                        // 4. In‑memory processing – e.g., obtain the byte array.
                        byte[] pdfBytes = pdfStream.ToArray();
                        Console.WriteLine($"PDF generated in memory. Size: {pdfBytes.Length} bytes.");

                        // Optional: write the PDF to disk for verification.
                        string outputPath = Path.Combine(Environment.CurrentDirectory, "ChartOutput.pdf");
                        File.WriteAllBytes(outputPath, pdfBytes);
                        Console.WriteLine($"PDF also written to disk at: {outputPath}");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}
