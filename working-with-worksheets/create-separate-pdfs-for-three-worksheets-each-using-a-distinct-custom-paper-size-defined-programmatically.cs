using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace CustomPaperSizePdfExport
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook with three worksheets
                Workbook workbook = new Workbook();

                // Ensure we have exactly three worksheets
                Worksheet sheet1 = workbook.Worksheets[0];
                sheet1.Name = "SheetA";

                int sheet2Idx = workbook.Worksheets.Add();
                Worksheet sheet2 = workbook.Worksheets[sheet2Idx];
                sheet2.Name = "SheetB";

                int sheet3Idx = workbook.Worksheets.Add();
                Worksheet sheet3 = workbook.Worksheets[sheet3Idx];
                sheet3.Name = "SheetC";

                // Populate each sheet with sample data
                PopulateSheet(sheet1, "Data for Sheet A");
                PopulateSheet(sheet2, "Data for Sheet B");
                PopulateSheet(sheet3, "Data for Sheet C");

                // Define distinct paper sizes for each sheet
                SetPaperSize(sheet1, PaperSizeType.PaperA5);      // Approx. 5.8 x 8.3 inches
                SetPaperSize(sheet2, PaperSizeType.PaperLetter); // 8.5 x 11 inches
                SetPaperSize(sheet3, PaperSizeType.PaperA6);      // Approx. 4.1 x 5.8 inches

                // Export each worksheet to its own PDF file
                ExportWorksheetToPdf(workbook, 0, "SheetA.pdf");
                ExportWorksheetToPdf(workbook, 1, "SheetB.pdf");
                ExportWorksheetToPdf(workbook, 2, "SheetC.pdf");

                Console.WriteLine("PDF files created successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }

        /// <summary>
        /// Fills the given worksheet with sample data.
        /// </summary>
        private static void PopulateSheet(Worksheet sheet, string header)
        {
            try
            {
                Cells cells = sheet.Cells;
                cells["A1"].PutValue(header);
                for (int row = 2; row <= 11; row++)
                {
                    cells[$"A{row}"].PutValue($"Item {row - 1}");
                    cells[$"B{row}"].PutValue((row - 1) * 10);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error populating sheet {sheet.Name}: {ex.Message}");
            }
        }

        /// <summary>
        /// Configures a worksheet to use a specific paper size.
        /// </summary>
        private static void SetPaperSize(Worksheet sheet, PaperSizeType paperSize)
        {
            try
            {
                sheet.PageSetup.PaperSize = paperSize;
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error setting paper size for sheet {sheet.Name}: {ex.Message}");
            }
        }

        /// <summary>
        /// Saves a single worksheet from the workbook as a PDF file.
        /// </summary>
        private static void ExportWorksheetToPdf(Workbook workbook, int sheetIndex, string outputPath)
        {
            try
            {
                // Create a temporary workbook containing only the desired sheet
                Workbook tempWb = new Workbook();
                tempWb.Worksheets.Clear();

                // Add a new empty sheet to the temporary workbook
                int newSheetIdx = tempWb.Worksheets.Add();
                Worksheet destSheet = tempWb.Worksheets[newSheetIdx];

                // Copy the source sheet into the destination sheet
                workbook.Worksheets[sheetIndex].Copy(destSheet, new CopyOptions());

                // Configure PDF save options
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = false
                };

                // Ensure the output directory exists
                string directory = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
                {
                    Directory.CreateDirectory(directory);
                }

                // Save the selected sheet as PDF
                tempWb.Save(outputPath, pdfOptions);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error exporting sheet index {sheetIndex} to PDF: {ex.Message}");
            }
        }
    }
}