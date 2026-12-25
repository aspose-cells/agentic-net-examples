using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Prepare a source workbook (if you already have one, skip this part)
            // -----------------------------------------------------------------
            string sourceFile = "source.xlsx";
            string backgroundImageFile = "bg.png";

            if (!File.Exists(sourceFile))
            {
                // Create a new workbook and add some sample data
                Workbook wb = new Workbook();
                Worksheet ws = wb.Worksheets[0];
                ws.Name = "OriginalSheet";

                // Sample data
                ws.Cells["A1"].PutValue("Item");
                ws.Cells["B1"].PutValue("Price");
                for (int i = 2; i <= 6; i++)
                {
                    ws.Cells[$"A{i}"].PutValue($"Product {i - 1}");
                    ws.Cells[$"B{i}"].PutValue(10 * (i - 1));
                }

                // Configure page setup
                ws.PageSetup.PrintArea = "A1:B6";
                ws.PageSetup.Orientation = PageOrientationType.Landscape;
                ws.PageSetup.PaperSize = PaperSizeType.PaperA4;
                ws.PageSetup.Zoom = 90;

                // Set a background image if the file exists
                if (File.Exists(backgroundImageFile))
                {
                    byte[] bgBytes = File.ReadAllBytes(backgroundImageFile);
                    ws.BackgroundImage = bgBytes; // Worksheet.BackgroundImage expects a byte[]
                }
                else
                {
                    Console.WriteLine($"Background image file \"{backgroundImageFile}\" not found. Continuing without background.");
                }

                // Save the source workbook
                wb.Save(sourceFile);
                Console.WriteLine($"Created source workbook \"{sourceFile}\".");
            }

            // -----------------------------------------------------------------
            // 2. Load the source workbook and clone the first worksheet
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook(sourceFile);
            Worksheet sourceSheet = workbook.Worksheets[0];

            // Clone the worksheet using AddCopy (creates a new sheet with the same name + suffix)
            int clonedIndex = workbook.Worksheets.AddCopy(sourceSheet.Name);
            Worksheet clonedSheet = workbook.Worksheets[clonedIndex];
            clonedSheet.Name = sourceSheet.Name + "_Clone";

            // -----------------------------------------------------------------
            // 3. Preserve original PageSetup configuration
            // -----------------------------------------------------------------
            // PageSetup.Copy requires a CopyOptions instance
            CopyOptions copyOptions = new CopyOptions();
            clonedSheet.PageSetup.Copy(sourceSheet.PageSetup, copyOptions);
            Console.WriteLine("PageSetup configuration copied to cloned worksheet.");

            // -----------------------------------------------------------------
            // 4. Copy background image (if any)
            // -----------------------------------------------------------------
            if (sourceSheet.BackgroundImage != null && sourceSheet.BackgroundImage.Length > 0)
            {
                // Assign the same byte array to the cloned sheet
                clonedSheet.BackgroundImage = sourceSheet.BackgroundImage;
                Console.WriteLine("Background image copied to cloned worksheet.");
            }
            else
            {
                Console.WriteLine("Source worksheet does not contain a background image. Skipping image copy.");
            }

            // -----------------------------------------------------------------
            // 5. Save the workbook with the cloned sheet
            // -----------------------------------------------------------------
            string outputFile = "cloned.xlsx";
            workbook.Save(outputFile);
            Console.WriteLine($"Workbook saved with cloned worksheet as \"{outputFile}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}