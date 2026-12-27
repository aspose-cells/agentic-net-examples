using System;
using System.IO;
using System.Text;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AddPdfAttachmentDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for the intermediate and final PDF files
            const string workbookPath = "input.xlsx";
            const string intermediatePdfPath = "workbook.pdf";
            const string finalPdfPath = "workbook_with_summary.pdf";
            const string summaryTextPath = "SummaryReport.txt";

            // -----------------------------------------------------------------
            // 1. Load or create a workbook
            // -----------------------------------------------------------------
            Workbook workbook;
            if (File.Exists(workbookPath))
            {
                try
                {
                    workbook = new Workbook(workbookPath);
                    Console.WriteLine($"Loaded workbook from \"{workbookPath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to load workbook: {ex.Message}");
                    return;
                }
            }
            else
            {
                // Create a simple workbook with sample data if the file does not exist
                workbook = new Workbook();
                Worksheet ws = workbook.Worksheets[0];
                ws.Name = "Data";

                // Header
                ws.Cells["A1"].PutValue("Item");
                ws.Cells["B1"].PutValue("Quantity");
                ws.Cells["C1"].PutValue("Price");

                // Sample rows
                ws.Cells["A2"].PutValue("Apple");
                ws.Cells["B2"].PutValue(10);
                ws.Cells["C2"].PutValue(0.5);

                ws.Cells["A3"].PutValue("Orange");
                ws.Cells["B3"].PutValue(8);
                ws.Cells["C3"].PutValue(0.6);

                ws.Cells["A4"].PutValue("Banana");
                ws.Cells["B4"].PutValue(15);
                ws.Cells["C4"].PutValue(0.3);

                // Save the sample workbook for future runs
                try
                {
                    workbook.Save(workbookPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Sample workbook created and saved as \"{workbookPath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to save sample workbook: {ex.Message}");
                    return;
                }
            }

            // -----------------------------------------------------------------
            // 2. Generate a textual summary report from the workbook data
            // -----------------------------------------------------------------
            string summaryReport;
            try
            {
                Worksheet dataSheet = workbook.Worksheets["Data"];
                if (dataSheet == null)
                {
                    Console.WriteLine("Worksheet named \"Data\" not found. Using the first worksheet.");
                    dataSheet = workbook.Worksheets[0];
                }

                Cells cells = dataSheet.Cells;
                int lastRow = cells.MaxDataRow; // zero‑based index of the last row containing data
                int quantityCol = cells["B1"].Column; // column B
                int priceCol = cells["C1"].Column;    // column C

                double totalQuantity = 0;
                double totalValue = 0;

                // Start from row 2 (index 1) because row 1 holds headers
                for (int row = 1; row <= lastRow; row++)
                {
                    object qtyObj = cells[row, quantityCol].Value;
                    object priceObj = cells[row, priceCol].Value;

                    double qty = 0, price = 0;
                    if (qtyObj != null && double.TryParse(qtyObj.ToString(), out double q)) qty = q;
                    if (priceObj != null && double.TryParse(priceObj.ToString(), out double p)) price = p;

                    totalQuantity += qty;
                    totalValue += qty * price;
                }

                StringBuilder sb = new StringBuilder();
                sb.AppendLine("=== Workbook Summary Report ===");
                sb.AppendLine($"Generated on: {DateTime.Now}");
                sb.AppendLine($"Worksheet: {dataSheet.Name}");
                sb.AppendLine($"Rows processed (excluding header): {lastRow}");
                sb.AppendLine($"Total Quantity: {totalQuantity}");
                sb.AppendLine($"Total Value (Quantity × Price): {totalValue:C2}");
                summaryReport = sb.ToString();

                Console.WriteLine("Summary report generated successfully.");
                Console.WriteLine(summaryReport);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error while generating summary: {ex.Message}");
                return;
            }

            // -----------------------------------------------------------------
            // 3. Export the workbook to PDF (intermediate file)
            // -----------------------------------------------------------------
            try
            {
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Example of a custom option – one page per worksheet
                    OnePagePerSheet = true
                };

                workbook.Save(intermediatePdfPath, pdfOptions);
                Console.WriteLine($"Workbook exported to PDF as \"{intermediatePdfPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to export workbook to PDF: {ex.Message}");
                return;
            }

            // -----------------------------------------------------------------
            // 4. Save the summary report as a separate text file (acts as an attachment)
            // -----------------------------------------------------------------
            try
            {
                File.WriteAllText(summaryTextPath, summaryReport, Encoding.UTF8);
                Console.WriteLine($"Summary report saved as \"{summaryTextPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save summary report: {ex.Message}");
                return;
            }

            // -----------------------------------------------------------------
            // 5. Rename the intermediate PDF to the final name (no actual PDF attachment)
            // -----------------------------------------------------------------
            try
            {
                if (File.Exists(finalPdfPath))
                {
                    File.Delete(finalPdfPath);
                }
                File.Move(intermediatePdfPath, finalPdfPath);
                Console.WriteLine($"Final PDF saved as \"{finalPdfPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to rename PDF file: {ex.Message}");
                return;
            }

            // -----------------------------------------------------------------
            // 6. Clean up intermediate files (optional)
            // -----------------------------------------------------------------
            try
            {
                // No intermediate PDF remains after rename, but keep this block for future use
                if (File.Exists(intermediatePdfPath))
                {
                    File.Delete(intermediatePdfPath);
                    Console.WriteLine("Intermediate PDF file removed.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Could not delete intermediate PDF: {ex.Message}");
            }

            Console.WriteLine("Process completed successfully.");
        }
    }
}