// Title: Copy worksheet page setup and set left margin to 0.5 inches using Aspose.Cells for .NET
// Common Searches: Aspose.Cells copy page setup from one worksheet to another C# | Set left margin to 0.5 inches in an Excel worksheet with Aspose.Cells | C# example for copying page setup and adjusting margins using Aspose.Cells | How to modify worksheet margins after copying page setup in Aspose.Cells | Copy worksheet page settings and change left margin in .NET Aspose.Cells
// Tags: page setup copyoptions Aspose.Cells | worksheet margin configuration inches | copy worksheet page settings .NET | programmatic Excel margin adjustment | Aspose.Cells page setup API usage

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsPageSetupCopy
{
    // The example creates sample source and destination workbooks if they do not exist, loads them, copies the entire page setup from the first worksheet of the source workbook to the first worksheet of the destination workbook using the CopyOptions class, then sets the destination worksheet's left margin to 0.5 inches before saving the modified file.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for the source and destination workbooks
            string sourcePath = "source.xlsx";
            string destPath = "dest.xlsx";
            string resultPath = "dest_modified.xlsx";

            try
            {
                // -------------------------------------------------
                // 1. Ensure a source workbook exists (create a sample if missing)
                // -------------------------------------------------
                if (!File.Exists(sourcePath))
                {
                    Console.WriteLine($"Source file \"{sourcePath}\" not found. Creating a sample workbook.");

                    Workbook sampleSource = new Workbook();
                    Worksheet srcSheet = sampleSource.Worksheets[0];
                    srcSheet.Name = "SourceSheet";

                    // Populate some data
                    srcSheet.Cells["A1"].PutValue("Sample");
                    srcSheet.Cells["B2"].PutValue(123);

                    // Configure some page setup values to demonstrate copying
                    srcSheet.PageSetup.PrintArea = "A1:B10";
                    srcSheet.PageSetup.Orientation = PageOrientationType.Landscape;
                    srcSheet.PageSetup.PaperSize = PaperSizeType.PaperA4;
                    srcSheet.PageSetup.LeftMargin = 1.0;   // 1 inch
                    srcSheet.PageSetup.RightMargin = 1.0;
                    srcSheet.PageSetup.TopMargin = 0.75;
                    srcSheet.PageSetup.BottomMargin = 0.75;

                    sampleSource.Save(sourcePath, SaveFormat.Xlsx);
                    Console.WriteLine($"Sample source workbook saved to \"{sourcePath}\".");
                }

                // -------------------------------------------------
                // 2. Ensure a destination workbook exists (create a blank one if missing)
                // -------------------------------------------------
                if (!File.Exists(destPath))
                {
                    Console.WriteLine($"Destination file \"{destPath}\" not found. Creating a blank workbook.");

                    Workbook blankDest = new Workbook();
                    Worksheet destSheet = blankDest.Worksheets[0];
                    destSheet.Name = "DestSheet";

                    // Add a little data so the file is not completely empty
                    destSheet.Cells["A1"].PutValue("Destination");
                    blankDest.Save(destPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Blank destination workbook saved to \"{destPath}\".");
                }

                // -------------------------------------------------
                // 3. Load both workbooks
                // -------------------------------------------------
                Workbook sourceWb = new Workbook(sourcePath);
                Workbook destWb = new Workbook(destPath);

                // Assume we work with the first worksheet in each workbook
                Worksheet sourceWs = sourceWb.Worksheets[0];
                Worksheet destWs = destWb.Worksheets[0];

                // -------------------------------------------------
                // 4. Copy page setup from source to destination
                // -------------------------------------------------
                // The Copy method now requires a CopyOptions argument
                CopyOptions copyOptions = new CopyOptions(); // default options copy all settings
                destWs.PageSetup.Copy(sourceWs.PageSetup, copyOptions);
                Console.WriteLine("Page setup copied from source worksheet to destination worksheet.");

                // -------------------------------------------------
                // 5. Modify the left margin of the destination worksheet to 0.5 inches
                // -------------------------------------------------
                destWs.PageSetup.LeftMargin = 0.5; // inches
                Console.WriteLine("Destination worksheet left margin set to 0.5 inches.");

                // -------------------------------------------------
                // 6. Save the modified destination workbook
                // -------------------------------------------------
                destWb.Save(resultPath, SaveFormat.Xlsx);
                Console.WriteLine($"Modified destination workbook saved as \"{resultPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
