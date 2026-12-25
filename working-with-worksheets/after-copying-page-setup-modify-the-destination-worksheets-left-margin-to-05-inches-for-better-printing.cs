using System;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // ------------------------------------------------------------
            // 1. Create a workbook and configure the source worksheet's page setup
            // ------------------------------------------------------------
            Workbook workbook = new Workbook();

            // Source worksheet (default first sheet)
            Worksheet sourceSheet = workbook.Worksheets[0];
            sourceSheet.Name = "Source";

            // Example page setup settings for the source sheet
            sourceSheet.PageSetup.Orientation = PageOrientationType.Landscape;
            sourceSheet.PageSetup.PaperSize = PaperSizeType.PaperA4;
            sourceSheet.PageSetup.LeftMargin = 1.0;   // 1 inch
            sourceSheet.PageSetup.RightMargin = 1.0;  // 1 inch
            sourceSheet.PageSetup.TopMargin = 0.75;   // 0.75 inch
            sourceSheet.PageSetup.BottomMargin = 0.75; // 0.75 inch

            // ------------------------------------------------------------
            // 2. Add a destination worksheet
            // ------------------------------------------------------------
            int destIndex = workbook.Worksheets.Add();
            Worksheet destSheet = workbook.Worksheets[destIndex];
            destSheet.Name = "Destination";

            // ------------------------------------------------------------
            // 3. Copy the entire page setup from source to destination manually
            // ------------------------------------------------------------
            destSheet.PageSetup.Orientation = sourceSheet.PageSetup.Orientation;
            destSheet.PageSetup.PaperSize = sourceSheet.PageSetup.PaperSize;
            destSheet.PageSetup.LeftMargin = sourceSheet.PageSetup.LeftMargin;
            destSheet.PageSetup.RightMargin = sourceSheet.PageSetup.RightMargin;
            destSheet.PageSetup.TopMargin = sourceSheet.PageSetup.TopMargin;
            destSheet.PageSetup.BottomMargin = sourceSheet.PageSetup.BottomMargin;

            // ------------------------------------------------------------
            // 4. Adjust the left margin of the destination worksheet to 0.5 inches
            // ------------------------------------------------------------
            destSheet.PageSetup.LeftMargin = 0.5; // 0.5 inch for better printing

            // ------------------------------------------------------------
            // 5. Save the workbook to verify the changes
            // ------------------------------------------------------------
            string outputPath = "PageSetupCopyAndMargin.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook saved to '{outputPath}'.");
            Console.WriteLine("Page setup copied and left margin set to 0.5 inches on the destination sheet.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}