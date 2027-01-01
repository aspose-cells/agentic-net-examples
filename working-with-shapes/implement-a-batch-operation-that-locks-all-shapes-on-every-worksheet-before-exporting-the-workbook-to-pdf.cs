using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

namespace LockShapesAndExportPdf
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the source Excel file. Change as needed.
            const string inputPath = "input.xlsx";
            // Path for the generated PDF file.
            const string outputPdfPath = "output.pdf";

            // Ensure the license is set if you have one.
            // License license = new License();
            // license.SetLicense("Aspose.Cells.lic");

            Workbook workbook = null;

            // Load existing workbook or create a sample one if the file does not exist.
            if (File.Exists(inputPath))
            {
                try
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to load workbook: {ex.Message}");
                    return;
                }
            }
            else
            {
                Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a sample workbook.");
                workbook = CreateSampleWorkbook();
            }

            // Iterate through every worksheet and protect objects (shapes).
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                // Log existing shapes.
                for (int i = 0; i < sheet.Shapes.Count; i++)
                {
                    Shape shape = sheet.Shapes[i];
                    Console.WriteLine($"Found shape \"{shape.Name}\" on sheet \"{sheet.Name}\".");
                }

                // Protect the worksheet for objects (shapes). This prevents editing of shapes.
                try
                {
                    sheet.Protect(ProtectionType.Objects);
                    Console.WriteLine($"Worksheet \"{sheet.Name}\" protected for objects.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to protect worksheet \"{sheet.Name}\": {ex.Message}");
                }
            }

            // Prepare PDF save options.
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                // Example customizations (optional):
                // Compliance = PdfCompliance.PdfA1b,
                // OnePagePerSheet = true
            };

            // Save the workbook as PDF.
            try
            {
                workbook.Save(outputPdfPath, pdfOptions);
                Console.WriteLine($"Workbook successfully exported to PDF at \"{outputPdfPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save PDF: {ex.Message}");
            }
        }

        /// <summary>
        /// Creates a sample workbook with a couple of worksheets and shapes.
        /// This method is used only when the input file does not exist.
        /// </summary>
        /// <returns>A Workbook instance populated with sample data and shapes.</returns>
        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();

            // First worksheet with a rectangle and a line.
            Worksheet ws1 = wb.Worksheets[0];
            ws1.Name = "Sheet1";
            ws1.Cells["A1"].PutValue("Sample Data Sheet 1");
            ws1.Shapes.AddRectangle(1, 0, 0, 100, 100, 100);
            ws1.Shapes.AddLine(2, 0, 100, 100, 100, 1);

            // Second worksheet with a text box.
            Worksheet ws2 = wb.Worksheets.Add("Sheet2");
            ws2.Cells["A1"].PutValue("Sample Data Sheet 2");
            Shape txtBox = ws2.Shapes.AddShape(MsoDrawingType.TextBox, 1000, 1000, 2000, 1000, 0, 0);
            txtBox.Text = "Demo Shape";

            // Third worksheet (hidden) with a picture placeholder.
            Worksheet ws3 = wb.Worksheets.Add("HiddenSheet");
            ws3.IsVisible = false;
            ws3.Cells["A1"].PutValue("Hidden sheet content");

            // Save the sample workbook for reference (optional).
            try
            {
                wb.Save("sample_created.xlsx");
                Console.WriteLine("Sample workbook \"sample_created.xlsx\" created.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save sample workbook: {ex.Message}");
            }

            return wb;
        }
    }
}