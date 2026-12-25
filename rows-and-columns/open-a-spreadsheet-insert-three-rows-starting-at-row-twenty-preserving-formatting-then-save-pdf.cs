using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

class Program
{
    static void Main(string[] args)
    {
        // Define input and output file paths
        string inputPath = "input.xlsx";
        string outputPdfPath = "output.pdf";

        // Load or create a workbook
        Workbook workbook;
        if (File.Exists(inputPath))
        {
            try
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load \"{inputPath}\": {ex.Message}");
                return;
            }
        }
        else
        {
            // If the input file does not exist, create a sample workbook
            workbook = new Workbook();
            Worksheet ws = workbook.Worksheets[0];
            ws.Name = "Sheet1";

            // Populate some sample data and formatting up to row 25
            for (int i = 0; i < 25; i++)
            {
                ws.Cells[i, 0].PutValue($"Row {i + 1} Col A");
                ws.Cells[i, 1].PutValue($"Row {i + 1} Col B");
                // Apply a simple style to demonstrate preservation
                Style style = ws.Cells[i, 0].GetStyle();
                style.Font.Color = System.Drawing.Color.Blue;
                style.Font.IsBold = (i % 2 == 0);
                ws.Cells[i, 0].SetStyle(style);
                ws.Cells[i, 1].SetStyle(style);
            }

            // Save the sample workbook so the user can see it if desired
            try
            {
                workbook.Save(inputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Sample workbook created at \"{inputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save sample workbook: {ex.Message}");
                return;
            }
        }

        // Insert three rows starting at row 20 (zero‑based index 19)
        try
        {
            Worksheet worksheet = workbook.Worksheets[0];
            // InsertRows(rowIndex, totalRows, copyStyle)
            // copyStyle = true ensures that the formatting of the row above is copied to the new rows
            worksheet.Cells.InsertRows(19, 3, true);
            Console.WriteLine("Inserted 3 rows at row 20, preserving formatting.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error inserting rows: {ex.Message}");
            return;
        }

        // Save the workbook as PDF
        try
        {
            // You can customize PDF options if needed
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                // Example: one page per worksheet
                OnePagePerSheet = true
            };

            workbook.Save(outputPdfPath, pdfOptions);
            Console.WriteLine($"Workbook successfully saved as PDF to \"{outputPdfPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to save PDF: {ex.Message}");
        }
    }
}