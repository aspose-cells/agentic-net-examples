using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Paths for the workbook and optional background image
            string inputWorkbookPath = "sample.xlsx";
            string outputWorkbookPath = "cleared_background.xlsx";
            string backgroundImagePath = "background.png";

            Workbook workbook;

            // Load an existing workbook if it exists; otherwise create a new one
            if (File.Exists(inputWorkbookPath))
            {
                workbook = new Workbook(inputWorkbookPath);
                Console.WriteLine($"Loaded workbook from \"{inputWorkbookPath}\".");
            }
            else
            {
                workbook = new Workbook();
                Console.WriteLine("Created a new workbook because the input file was not found.");
            }

            // Access the first worksheet
            Worksheet worksheet = workbook.Worksheets[0];
            Console.WriteLine($"Operating on worksheet: \"{worksheet.Name}\".");

            // OPTIONAL: Set a background image first (demonstration purpose)
            if (File.Exists(backgroundImagePath))
            {
                // Read image bytes and assign to the BackgroundImage property
                byte[] imgBytes = File.ReadAllBytes(backgroundImagePath);
                worksheet.BackgroundImage = imgBytes;
                Console.WriteLine($"Background image set from \"{backgroundImagePath}\".");
            }
            else
            {
                Console.WriteLine($"Background image file \"{backgroundImagePath}\" not found; skipping image assignment.");
            }

            // Clear the worksheet's background image by assigning null
            worksheet.BackgroundImage = null;
            Console.WriteLine("Worksheet background image cleared (assigned null).");

            // Save the modified workbook
            workbook.Save(outputWorkbookPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to \"{outputWorkbookPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}