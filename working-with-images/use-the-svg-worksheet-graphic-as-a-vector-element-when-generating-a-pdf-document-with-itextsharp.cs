using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace SvgWorksheetToPdf
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a sample workbook (or load an existing one)
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate some data so the SVG is not empty
                sheet.Cells["A1"].PutValue("Product");
                sheet.Cells["B1"].PutValue("Quantity");
                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["A3"].PutValue("Orange");
                sheet.Cells["B3"].PutValue(85);
                sheet.Cells["A4"].PutValue("Banana");
                sheet.Cells["B4"].PutValue(150);

                // -----------------------------------------------------------------
                // 2. (Optional) Render the worksheet to SVG (vector format)
                // -----------------------------------------------------------------
                ImageOrPrintOptions svgOptions = new ImageOrPrintOptions
                {
                    ImageType = Aspose.Cells.Drawing.ImageType.Svg,
                    OnePagePerSheet = true
                };

                using (MemoryStream svgStream = new MemoryStream())
                {
                    SheetRender renderer = new SheetRender(sheet, svgOptions);
                    renderer.ToImage(0, svgStream);
                    svgStream.Position = 0;

                    using (StreamReader reader = new StreamReader(svgStream))
                    {
                        string svgContent = reader.ReadToEnd();
                        Console.WriteLine("SVG content generated (length: {0})", svgContent.Length);
                    }
                }

                // -----------------------------------------------------------------
                // 3. Save the workbook directly as PDF (vector content preserved)
                // -----------------------------------------------------------------
                string pdfPath = "WorksheetFromSvg.pdf";

                // Ensure the output directory exists
                string pdfDirectory = Path.GetDirectoryName(Path.GetFullPath(pdfPath));
                if (!Directory.Exists(pdfDirectory))
                {
                    Directory.CreateDirectory(pdfDirectory);
                }

                // Save as PDF using Aspose.Cells (vector graphics are retained)
                workbook.Save(pdfPath, SaveFormat.Pdf);

                Console.WriteLine($"PDF generated successfully: {Path.GetFullPath(pdfPath)}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}