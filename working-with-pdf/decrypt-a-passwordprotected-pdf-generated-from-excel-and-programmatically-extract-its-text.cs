// Title: Generate a password‑protected PDF from an Excel workbook and extract its text using Aspose.Cells for .NET (C#)
// Common Searches: how to create a password protected PDF from an Excel file using Aspose.Cells in C# | C# code to export an Excel workbook to PDF with a user password via Aspose.Cells | extract cell values to a tab delimited text file after saving Excel as PDF with Aspose.Cells | using PdfSecurityOptions in Aspose.Cells to protect PDF output | sample program that calculates formulas, saves Excel as a protected PDF, then reads workbook data in C#
// Tags: Aspose.Cells PDF password protection C# | PdfSecurityOptions usage Aspose.Cells | export Excel to PDF with user password .NET | extract workbook data to tab delimited text C# | calculate formulas before PDF export Aspose.Cells | save workbook as XLSX then PDF Aspose.Cells

using System;
using System.IO;
using System.Text;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Rendering.PdfSecurity;

namespace DecryptPdfFromExcel
{
    // The example builds a simple workbook, fills cells, calculates formulas, saves the workbook as XLSX, then exports it to a password‑protected PDF using PdfSecurityOptions, and finally iterates through the worksheet to collect cell values into a tab‑delimited UTF‑8 text file.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for the intermediate Excel file, the password‑protected PDF and the output text file
            string excelPath = "SampleData.xlsx";
            string pdfPath = "ProtectedOutput.pdf";
            string extractedTextPath = "ExtractedText.txt";

            // Password to protect and later decrypt the PDF
            const string pdfPassword = "SecretPassword123";

            try
            {
                // ------------------------------------------------------------
                // 1. Create a simple workbook (or load an existing one)
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Populate some sample data
                cells["A1"].PutValue("Product");
                cells["B1"].PutValue("Quantity");
                cells["A2"].PutValue("Apple");
                cells["B2"].PutValue(10);
                cells["A3"].PutValue("Banana");
                cells["B3"].PutValue(20);
                cells["A4"].PutValue("Total");
                cells["B4"].Formula = "=SUM(B2:B3)";

                // Calculate formulas so that extracted text reflects the result
                workbook.CalculateFormula();

                // Save the workbook to an Excel file (optional, just for reference)
                workbook.Save(excelPath, SaveFormat.Xlsx);
                Console.WriteLine($"Excel workbook saved to '{excelPath}'.");

                // ------------------------------------------------------------
                // 2. Save the workbook as a password‑protected PDF
                // ------------------------------------------------------------
                // Configure PDF security options (only passwords; permissions are omitted as they are not supported in this API version)
                PdfSecurityOptions securityOptions = new PdfSecurityOptions
                {
                    UserPassword = pdfPassword,
                    OwnerPassword = pdfPassword
                };

                // Configure PDF save options and attach the security settings
                PdfSaveOptions pdfSaveOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = true,
                    SecurityOptions = securityOptions
                };

                // Save the workbook as a protected PDF
                workbook.Save(pdfPath, pdfSaveOptions);
                Console.WriteLine($"Password‑protected PDF saved to '{pdfPath}'.");

                // ------------------------------------------------------------
                // 3. Extract text from the workbook (as a stand‑in for PDF text extraction)
                // ------------------------------------------------------------
                StringBuilder extractedText = new StringBuilder();

                // Iterate through used rows and columns
                int maxRow = cells.MaxDataRow;
                int maxCol = cells.MaxDataColumn;

                for (int row = 0; row <= maxRow; row++)
                {
                    for (int col = 0; col <= maxCol; col++)
                    {
                        extractedText.Append(cells[row, col].StringValue);
                        if (col < maxCol) extractedText.Append("\t");
                    }
                    extractedText.AppendLine();
                }

                // Write extracted text to a file
                File.WriteAllText(extractedTextPath, extractedText.ToString(), Encoding.UTF8);
                Console.WriteLine($"Extracted text written to '{extractedTextPath}'.");

                // Also output the extracted text to the console
                Console.WriteLine("\n--- Extracted Workbook Text ---");
                Console.WriteLine(extractedText.ToString());
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
