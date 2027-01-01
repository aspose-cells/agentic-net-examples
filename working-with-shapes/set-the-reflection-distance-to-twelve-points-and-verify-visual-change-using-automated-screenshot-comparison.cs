using System;
using System.IO;
using System.Drawing.Imaging;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

class Program
{
    static void Main()
    {
        try
        {
            // Create a temporary directory for all generated files
            string outputDir = Path.Combine(Path.GetTempPath(), "AsposeReflectionDemo");
            Directory.CreateDirectory(outputDir);

            string workbookPath = Path.Combine(outputDir, "ReflectionDistanceDemo.xlsx");
            string imgBeforePath = Path.Combine(outputDir, "before.png");
            string imgAfterPath = Path.Combine(outputDir, "after.png");

            // 1. Create a new workbook and add a rectangle shape
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            // Add a rectangle shape (row, column, upper-left pixel, left pixel, width, height)
            Shape rect = ws.Shapes.AddRectangle(2, 2, 50, 50, 200, 100);
            rect.Line.Weight = 1.5; // Make the outline visible

            // 2. Render the worksheet before changing reflection distance
            RenderWorksheetToImage(wb, imgBeforePath);

            // 3. Apply reflection effect with a distance of 12 points
            ReflectionEffect reflection = rect.Reflection;
            reflection.Distance = 12;                     // Desired distance
            reflection.Type = ReflectionEffectType.FullReflectionTouching;
            reflection.Transparency = 0.2;
            reflection.Size = 80;
            reflection.Blur = 5;

            // 4. Render the worksheet after applying the reflection effect
            RenderWorksheetToImage(wb, imgAfterPath);

            // 5. Save the workbook (optional, for manual inspection)
            wb.Save(workbookPath, SaveFormat.Xlsx);

            // 6. Compare the two images
            bool imagesDiffer = CompareImages(imgBeforePath, imgAfterPath, out int diffPixels);

            Console.WriteLine($"Workbook saved to: {workbookPath}");
            Console.WriteLine($"Before image: {imgBeforePath}");
            Console.WriteLine($"After image: {imgAfterPath}");
            Console.WriteLine($"Pixel differences detected (byte differences): {diffPixels}");

            if (imagesDiffer)
                Console.WriteLine("SUCCESS: Reflection distance change produced a visual difference.");
            else
                Console.WriteLine("FAILURE: No visual difference detected. Reflection distance may not have been applied.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }

    // Renders the first worksheet of the workbook to a PNG image.
    private static void RenderWorksheetToImage(Workbook workbook, string outputPath)
    {
        try
        {
            // Configure rendering options (PNG is inferred from the file extension)
            ImageOrPrintOptions options = new ImageOrPrintOptions
            {
                OnePagePerSheet = true,
                Transparent = false,
                HorizontalResolution = 96,
                VerticalResolution = 96
            };

            // Render the first sheet (index 0) to an image file
            SheetRender sr = new SheetRender(workbook.Worksheets[0], options);
            sr.ToImage(0, outputPath);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error rendering worksheet to image: {ex.Message}");
        }
    }

    // Compares two image files byte by byte.
    // Returns true if any byte differs, false if files are identical.
    private static bool CompareImages(string pathA, string pathB, out int differingBytes)
    {
        differingBytes = 0;

        if (!File.Exists(pathA) || !File.Exists(pathB))
        {
            Console.WriteLine("One or both image files do not exist.");
            return true;
        }

        try
        {
            byte[] bytesA = File.ReadAllBytes(pathA);
            byte[] bytesB = File.ReadAllBytes(pathB);

            if (bytesA.Length != bytesB.Length)
            {
                Console.WriteLine("Images have different sizes; treating as different.");
                differingBytes = -1;
                return true;
            }

            for (int i = 0; i < bytesA.Length; i++)
            {
                if (bytesA[i] != bytesB[i])
                    differingBytes++;
            }

            return differingBytes > 0;
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error comparing images: {ex.Message}");
            return true;
        }
    }
}