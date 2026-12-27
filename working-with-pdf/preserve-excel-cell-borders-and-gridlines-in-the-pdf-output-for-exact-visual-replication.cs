using System;
using System.IO;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Rendering;

class Program
{
    static void Main()
    {
        // Paths for input Excel file and output PDF file
        string inputPath = Path.Combine(Directory.GetCurrentDirectory(), "input.xlsx");
        string outputPath = Path.Combine(Directory.GetCurrentDirectory(), "output.pdf");

        // Ensure the input file exists; if not, create a sample workbook with borders and gridlines
        if (!File.Exists(inputPath))
        {
            try
            {
                CreateSampleWorkbook(inputPath);
                Console.WriteLine($"Sample workbook created at: {inputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Failed to create sample workbook:");
                Console.WriteLine(ex.Message);
                return;
            }
        }

        try
        {
            // Load the workbook
            Workbook workbook = new Workbook(inputPath);

            // ------------------------------------------------------------
            // 1. Make sure gridlines are visible on each worksheet
            // ------------------------------------------------------------
            foreach (Worksheet ws in workbook.Worksheets)
            {
                ws.IsGridlinesVisible = true; // Preserve Excel gridlines in the PDF
            }

            // ------------------------------------------------------------
            // 2. (Optional) Add explicit borders to a range to demonstrate border preservation
            // ------------------------------------------------------------
            Worksheet firstSheet = workbook.Worksheets[0];
            // Define a range (A1:D5) and apply a thick border around it
            Aspose.Cells.Range range = firstSheet.Cells.CreateRange("A1", "D5");
            Style borderStyle = workbook.CreateStyle();
            borderStyle.Borders[BorderType.TopBorder].LineStyle = CellBorderType.Thick;
            borderStyle.Borders[BorderType.BottomBorder].LineStyle = CellBorderType.Thick;
            borderStyle.Borders[BorderType.LeftBorder].LineStyle = CellBorderType.Thick;
            borderStyle.Borders[BorderType.RightBorder].LineStyle = CellBorderType.Thick;
            borderStyle.Borders[BorderType.TopBorder].Color = Color.Black;
            borderStyle.Borders[BorderType.BottomBorder].Color = Color.Black;
            borderStyle.Borders[BorderType.LeftBorder].Color = Color.Black;
            borderStyle.Borders[BorderType.RightBorder].Color = Color.Black;
            range.ApplyStyle(borderStyle, new StyleFlag { Borders = true });

            // ------------------------------------------------------------
            // 3. Configure PDF save options to retain gridlines and borders
            // ------------------------------------------------------------
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                // Ensure gridlines are rendered; the default is Dotted
                GridlineType = GridlineType.Dotted,

                // Keep each worksheet on a separate page (helps visual fidelity)
                OnePagePerSheet = true

                // Optional: set compliance if required (e.g., PDF/A-1b)
                // Compliance = PdfCompliance.PdfA1b
            };

            // Ensure the output directory exists
            string outputDir = Path.GetDirectoryName(outputPath);
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            // ------------------------------------------------------------
            // 4. Save the workbook as PDF with the configured options
            // ------------------------------------------------------------
            workbook.Save(outputPath, pdfOptions);
            Console.WriteLine($"PDF successfully saved to: {outputPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while converting Excel to PDF:");
            Console.WriteLine(ex.Message);
        }
    }

    /// <summary>
    /// Creates a simple workbook with some data, gridlines enabled, and a bordered range.
    /// This method is used only when the expected input file does not exist.
    /// </summary>
    /// <param name="filePath">Full path where the workbook will be saved.</param>
    private static void CreateSampleWorkbook(string filePath)
    {
        Workbook wb = new Workbook();
        Worksheet ws = wb.Worksheets[0];
        ws.Name = "SampleData";

        // Populate sample data
        ws.Cells["A1"].PutValue("Product");
        ws.Cells["B1"].PutValue("Quantity");
        ws.Cells["C1"].PutValue("Price");
        ws.Cells["A2"].PutValue("Apple");
        ws.Cells["B2"].PutValue(10);
        ws.Cells["C2"].PutValue(0.5);
        ws.Cells["A3"].PutValue("Banana");
        ws.Cells["B3"].PutValue(20);
        ws.Cells["C3"].PutValue(0.3);
        ws.Cells["A4"].PutValue("Total");
        ws.Cells["B4"].Formula = "=SUM(B2:B3)";
        ws.Cells["C4"].Formula = "=SUMPRODUCT(B2:B3,C2:C3)";

        // Ensure gridlines are visible
        ws.IsGridlinesVisible = true;

        // Apply a border around the data table (A1:C4)
        Aspose.Cells.Range dataRange = ws.Cells.CreateRange("A1", "C4");
        Style borderStyle = wb.CreateStyle();
        borderStyle.Borders[BorderType.TopBorder].LineStyle = CellBorderType.Thin;
        borderStyle.Borders[BorderType.BottomBorder].LineStyle = CellBorderType.Thin;
        borderStyle.Borders[BorderType.LeftBorder].LineStyle = CellBorderType.Thin;
        borderStyle.Borders[BorderType.RightBorder].LineStyle = CellBorderType.Thin;
        borderStyle.Borders[BorderType.TopBorder].Color = Color.DarkGray;
        borderStyle.Borders[BorderType.BottomBorder].Color = Color.DarkGray;
        borderStyle.Borders[BorderType.LeftBorder].Color = Color.DarkGray;
        borderStyle.Borders[BorderType.RightBorder].Color = Color.DarkGray;
        dataRange.ApplyStyle(borderStyle, new StyleFlag { Borders = true });

        // Auto-fit columns for better appearance
        ws.AutoFitColumns();

        // Save the workbook
        wb.Save(filePath, SaveFormat.Xlsx);
    }
}