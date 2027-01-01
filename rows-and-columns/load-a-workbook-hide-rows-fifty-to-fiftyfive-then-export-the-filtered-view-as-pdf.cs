// Title: Hide rows 50‑55 in an Excel worksheet and export the visible area to PDF with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# hide rows 50 to 55 before saving as PDF | How to exclude hidden rows when converting an Excel file to PDF using Aspose.Cells | C# code to hide a range of rows in a workbook and generate PDF output | Export Excel to PDF while removing hidden rows with Aspose.Cells .NET | Set Row.IsHidden for rows 50‑55 and save workbook as PDF in C#
// Tags: hide specific rows using Row.IsHidden Aspose.Cells | Excel to PDF conversion with hidden rows omitted | PdfSaveOptions OnePagePerSheet configuration | C# sample workbook creation Aspose.Cells | export visible worksheet area to PDF

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

// The example loads an existing workbook (or creates a sample one), hides rows 50‑55 by setting each Row.IsHidden property, and then saves the worksheet to a PDF file using PdfSaveOptions with OnePagePerSheet enabled, ensuring that hidden rows are not included in the PDF output.
class Program
{
    static void Main()
    {
        // Paths for input Excel file and output PDF file
        string inputPath = "input.xlsx";
        string outputPath = "output.pdf";

        try
        {
            Workbook workbook;

            // Load existing workbook if it exists; otherwise create a sample workbook
            if (File.Exists(inputPath))
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
            }
            else
            {
                workbook = CreateSampleWorkbook();
                workbook.Save(inputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Sample workbook created and saved to \"{inputPath}\".");
            }

            // Hide rows 50 to 55 (zero‑based indices 49‑54)
            Worksheet sheet = workbook.Worksheets[0];
            for (int rowIndex = 49; rowIndex <= 54; rowIndex++)
            {
                // Use the Row.IsHidden property to hide the row
                sheet.Cells.Rows[rowIndex].IsHidden = true;
            }
            Console.WriteLine("Rows 50‑55 have been hidden.");

            // Prepare PDF save options (optional customizations can be added here)
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                OnePagePerSheet = true // Example: one page per worksheet
            };

            // Save the workbook as PDF; hidden rows will not appear in the PDF
            workbook.Save(outputPath, pdfOptions);
            Console.WriteLine($"Workbook exported to PDF as \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }

    // Helper method to create a sample workbook with 100 rows of data
    private static Workbook CreateSampleWorkbook()
    {
        Workbook wb = new Workbook();
        Worksheet ws = wb.Worksheets[0];
        ws.Name = "SampleData";

        // Header
        ws.Cells["A1"].PutValue("RowNumber");
        ws.Cells["B1"].PutValue("Value");

        // Populate rows 1‑100
        for (int i = 2; i <= 101; i++)
        {
            ws.Cells[i - 1, 0].PutValue(i - 1);               // RowNumber column
            ws.Cells[i - 1, 1].PutValue($"Data {i - 1}");    // Value column
        }

        return wb;
    }
}
