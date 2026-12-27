using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace SheetSetPdfExportDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Define output PDF file path
            string outputPdfPath = Path.Combine(Directory.GetCurrentDirectory(), "SelectedSheets.pdf");

            try
            {
                // ------------------------------------------------------------
                // 1. Create a workbook with three worksheets and sample data
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();

                // Sheet 0 - default sheet
                Worksheet sheet0 = workbook.Worksheets[0];
                sheet0.Name = "FirstSheet";
                sheet0.Cells["A1"].PutValue("Data in First Sheet");
                sheet0.Cells["A2"].PutValue(123);

                // Sheet 1 - second sheet (will be omitted from PDF)
                Worksheet sheet1 = workbook.Worksheets.Add("SecondSheet");
                sheet1.Cells["A1"].PutValue("Data in Second Sheet (will be excluded)");
                sheet1.Cells["A2"].PutValue(456);
                // Optionally hide the sheet to demonstrate that SheetSet overrides visibility
                sheet1.IsVisible = true;

                // Sheet 2 - third sheet
                Worksheet sheet2 = workbook.Worksheets.Add("ThirdSheet");
                sheet2.Cells["A1"].PutValue("Data in Third Sheet");
                sheet2.Cells["A2"].PutValue(789);

                // ------------------------------------------------------------
                // 2. Configure PDF save options with a specific SheetSet
                // ------------------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions();

                // Create a SheetSet that includes only sheet indexes 0 and 2 (first and third sheets)
                // Sheet indexes are zero‑based.
                SheetSet selectedSheets = new SheetSet(new int[] { 0, 2 });
                pdfOptions.SheetSet = selectedSheets;

                // Optional: set additional PDF options (e.g., one page per sheet)
                pdfOptions.OnePagePerSheet = true;

                // ------------------------------------------------------------
                // 3. Save the workbook as a single PDF containing only the selected sheets
                // ------------------------------------------------------------
                workbook.Save(outputPdfPath, pdfOptions);

                Console.WriteLine($"PDF successfully created at: {outputPdfPath}");
                Console.WriteLine("Included sheets:");
                foreach (int idx in new int[] { 0, 2 })
                {
                    Console.WriteLine($" - Index {idx}: {workbook.Worksheets[idx].Name}");
                }
            }
            catch (Exception ex)
            {
                // Report any errors that occur during processing
                Console.Error.WriteLine("An error occurred while creating the PDF:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}