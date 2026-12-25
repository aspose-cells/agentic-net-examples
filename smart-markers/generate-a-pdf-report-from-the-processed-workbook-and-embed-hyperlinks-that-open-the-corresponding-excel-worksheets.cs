using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsPdfReport
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust as needed or pass via command line arguments
            string inputExcelPath = "input.xlsx";
            string outputPdfPath = "report.pdf";

            // Validate input file existence
            if (!File.Exists(inputExcelPath))
            {
                Console.Error.WriteLine($"Error: Input Excel file not found at '{Path.GetFullPath(inputExcelPath)}'.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputExcelPath);
                // Set FileName property – required for document hyperlinks that reference the file
                workbook.FileName = Path.GetFullPath(inputExcelPath);

                // Create (or reuse) a summary worksheet that will contain hyperlinks to each sheet
                int summaryIndex = workbook.Worksheets.Add();
                Worksheet summarySheet = workbook.Worksheets[summaryIndex];
                summarySheet.Name = "Summary";

                // Header
                summarySheet.Cells["A1"].PutValue("Worksheet");
                summarySheet.Cells["B1"].PutValue("Link to Sheet");

                // Apply bold style to header cells
                var headerStyle = summarySheet.Cells["A1"].GetStyle();
                headerStyle.Font.IsBold = true;
                summarySheet.Cells["A1"].SetStyle(headerStyle);
                headerStyle = summarySheet.Cells["B1"].GetStyle();
                headerStyle.Font.IsBold = true;
                summarySheet.Cells["B1"].SetStyle(headerStyle);

                int rowIndex = 2; // start from row 2 (1‑based index)

                // Iterate through all worksheets except the summary sheet itself
                foreach (Worksheet ws in workbook.Worksheets)
                {
                    if (ws.Name.Equals(summarySheet.Name, StringComparison.OrdinalIgnoreCase))
                        continue;

                    // Write sheet name
                    summarySheet.Cells[rowIndex, 0].PutValue(ws.Name);

                    // Build a document hyperlink that points to cell A1 of the target sheet
                    // Format: file://<full_path>#<SheetName>!A1
                    string hyperlinkAddress = $"file://{workbook.FileName}#{ws.Name}!A1";

                    // Add hyperlink to column B (single cell range)
                    summarySheet.Cells[rowIndex, 1].PutValue("Open Sheet");
                    summarySheet.Hyperlinks.Add(rowIndex, 1, rowIndex, 1, hyperlinkAddress);

                    // Style the hyperlink (blue & underlined)
                    var linkStyle = summarySheet.Cells[rowIndex, 1].GetStyle();
                    linkStyle.Font.Color = System.Drawing.Color.Blue;
                    linkStyle.Font.Underline = FontUnderlineType.Single;
                    summarySheet.Cells[rowIndex, 1].SetStyle(linkStyle);

                    rowIndex++;
                }

                // Adjust column widths for better appearance
                summarySheet.AutoFitColumns();

                // Prepare PDF save options – you can customize as needed
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = true,               // each worksheet on a separate PDF page
                    Compliance = PdfCompliance.PdfA1b    // optional PDF/A compliance
                };

                // Save the workbook as PDF
                workbook.Save(outputPdfPath, pdfOptions);

                Console.WriteLine($"PDF report generated successfully at '{Path.GetFullPath(outputPdfPath)}'.");
                Console.WriteLine("Hyperlinks in the PDF will open the original Excel file and navigate to the respective worksheets.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while generating the PDF report:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}