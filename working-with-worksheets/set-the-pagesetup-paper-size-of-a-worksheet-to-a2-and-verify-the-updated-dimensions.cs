using System;
using Aspose.Cells;

namespace PageSetupPaperSizeDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path where the workbook will be saved
            const string outputPath = "Worksheet_A2_PaperSize.xlsx";

            try
            {
                // 1. Create a new workbook (or load an existing one)
                Workbook workbook = new Workbook();

                // 2. Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];
                worksheet.Name = "A2Demo";

                // 3. Set the page‑setup paper size to A2
                //    PaperSizeType enumeration contains predefined sizes.
                worksheet.PageSetup.PaperSize = PaperSizeType.PaperA2;

                // 4. Verify that the paper size was set correctly
                PaperSizeType setSize = worksheet.PageSetup.PaperSize;
                Console.WriteLine($"Paper size set on worksheet \"{worksheet.Name}\": {setSize}");

                // Optional: Show the physical dimensions of A2 (in millimeters)
                // A2 = 420 mm × 594 mm
                if (setSize == PaperSizeType.PaperA2)
                {
                    const double widthMm = 420.0;
                    const double heightMm = 594.0;
                    Console.WriteLine($"Expected dimensions for A2: {widthMm} mm × {heightMm} mm");
                }
                else
                {
                    Console.WriteLine("The paper size is not A2; verification failed.");
                }

                // 5. Add a few sample cells so the file is not empty
                worksheet.Cells["A1"].PutValue("Demo of setting PaperSize to A2");
                worksheet.Cells["A2"].PutValue(DateTime.Now);

                // 6. Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while setting the page‑setup paper size:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}