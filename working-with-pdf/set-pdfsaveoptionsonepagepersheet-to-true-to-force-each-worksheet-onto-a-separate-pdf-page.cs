using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Charts;

namespace AsposeCellsPdfOnePagePerSheetDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Determine input and output file paths.
                // If an input Excel file is supplied as the first argument, load it.
                // Otherwise, create a sample workbook programmatically.
                string outputPdfPath = "WorkbookOnePagePerSheet.pdf";

                Workbook workbook;

                if (args.Length > 0 && File.Exists(args[0]))
                {
                    string inputExcelPath = args[0];
                    Console.WriteLine($"Loading workbook from \"{inputExcelPath}\"...");
                    workbook = new Workbook(inputExcelPath);
                }
                else
                {
                    Console.WriteLine("No input file provided or file not found. Creating a sample workbook...");

                    workbook = new Workbook();

                    // Worksheet 1 – simple data
                    Worksheet sheet1 = workbook.Worksheets[0];
                    sheet1.Name = "FirstSheet";
                    sheet1.Cells["A1"].PutValue("First Sheet Header");
                    for (int i = 1; i <= 30; i++)
                    {
                        sheet1.Cells[i, 0].PutValue($"Row {i} – Column A");
                        sheet1.Cells[i, 1].PutValue($"Row {i} – Column B");
                    }

                    // Worksheet 2 – more data
                    Worksheet sheet2 = workbook.Worksheets.Add("SecondSheet");
                    sheet2.Cells["A1"].PutValue("Second Sheet Header");
                    for (int i = 1; i <= 20; i++)
                    {
                        sheet2.Cells[i, 0].PutValue($"Item {i}");
                        sheet2.Cells[i, 1].PutValue(i * 10);
                    }

                    // Worksheet 3 – a chart (optional, demonstrates multi‑sheet handling)
                    Worksheet sheet3 = workbook.Worksheets.Add("ChartSheet");
                    sheet3.Cells["A1"].PutValue("Chart Example");
                    for (int i = 1; i <= 10; i++)
                    {
                        sheet3.Cells[i, 0].PutValue(i);
                        sheet3.Cells[i, 1].PutValue(Math.Sin(i));
                    }

                    // Add a line chart and bind data
                    int chartIndex = sheet3.Charts.Add(ChartType.Line, 5, 0, 25, 10);
                    sheet3.Charts[chartIndex].NSeries.Add("B1:B10", true);
                    sheet3.Charts[chartIndex].NSeries.CategoryData = "A1:A10";
                }

                // Configure PDF save options.
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Force each worksheet to be rendered on a separate PDF page.
                    OnePagePerSheet = true,

                    // Optional: embed standard Windows fonts to improve compatibility.
                    EmbedStandardWindowsFonts = true
                };

                // Save the workbook as PDF using the configured options.
                Console.WriteLine($"Saving workbook to PDF file \"{outputPdfPath}\" with OnePagePerSheet = true...");
                workbook.Save(outputPdfPath, pdfOptions);

                Console.WriteLine("PDF file saved successfully.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
                Environment.Exit(1);
            }
        }
    }
}