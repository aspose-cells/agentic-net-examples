using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsPdfCoverWithToc
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust as needed
            string inputWorkbookPath = "input.xlsx";
            string outputPdfPath = "output.pdf";

            try
            {
                // Load the source workbook (or create one if it does not exist)
                Workbook workbook;
                if (File.Exists(inputWorkbookPath))
                {
                    workbook = new Workbook(inputWorkbookPath);
                }
                else
                {
                    // Create a sample workbook with a few sheets for demonstration
                    workbook = new Workbook();

                    Worksheet sheet1 = workbook.Worksheets[0];
                    sheet1.Name = "Summary";
                    sheet1.Cells["A1"].PutValue("Summary data ...");

                    Worksheet sheet2 = workbook.Worksheets.Add("Data");
                    sheet2.Cells["A1"].PutValue("Data header");
                    sheet2.Cells["A2"].PutValue(123);
                    sheet2.Cells["A3"].PutValue(456);

                    Worksheet sheet3 = workbook.Worksheets.Add("Analysis");
                    sheet3.Cells["A1"].PutValue("Analysis results");
                }

                // -----------------------------------------------------------------
                // 1. Insert a cover page as the first worksheet
                // -----------------------------------------------------------------
                // Insert a new worksheet at index 0 (default type is Worksheet)
                Worksheet coverSheet = workbook.Worksheets.Insert(0, SheetType.Worksheet);
                coverSheet.Name = "Cover";

                // Title
                coverSheet.Cells["A1"].PutValue("Report Title");
                var titleStyle = coverSheet.Cells["A1"].GetStyle();
                titleStyle.Font.IsBold = true;
                titleStyle.Font.Size = 24;
                coverSheet.Cells["A1"].SetStyle(titleStyle);

                // Generation date
                coverSheet.Cells["A3"].PutValue($"Generated on: {DateTime.Now:G}");

                // -----------------------------------------------------------------
                // 2. Build a simple Table of Contents on the cover sheet
                // -----------------------------------------------------------------
                int tocStartRow = 6;
                coverSheet.Cells[tocStartRow, 0].PutValue("Table of Contents");
                var tocHeaderStyle = coverSheet.Cells[tocStartRow, 0].GetStyle();
                tocHeaderStyle.Font.IsBold = true;
                tocHeaderStyle.Font.Size = 16;
                coverSheet.Cells[tocStartRow, 0].SetStyle(tocHeaderStyle);

                int currentRow = tocStartRow + 2;
                for (int i = 1; i < workbook.Worksheets.Count; i++) // skip cover (index 0)
                {
                    Worksheet ws = workbook.Worksheets[i];
                    // Sheet name
                    coverSheet.Cells[currentRow, 0].PutValue(ws.Name);
                    // Placeholder for page number – will be replaced manually if needed
                    coverSheet.Cells[currentRow, 1].PutValue("Page ?");
                    currentRow++;
                }

                // -----------------------------------------------------------------
                // 3. Configure PDF save options
                // -----------------------------------------------------------------
                PdfSaveOptions pdfSaveOptions = new PdfSaveOptions
                {
                    // Each worksheet starts on a new page – makes TOC easier to read
                    OnePagePerSheet = true,
                    // Example compliance – PDF/A‑1b
                    Compliance = PdfCompliance.PdfA1b,
                    // Optional: embed standard Windows fonts
                    EmbedStandardWindowsFonts = true,
                    // Optional: set a producer string
                    Producer = "Aspose.Cells PDF Generator"
                };

                // -----------------------------------------------------------------
                // 4. Save the workbook as PDF with the configured options
                // -----------------------------------------------------------------
                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputPdfPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPdfPath, pdfSaveOptions);

                Console.WriteLine($"PDF successfully created: {outputPdfPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while converting the workbook to PDF:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}