// Title: Insert a Base64‑encoded PNG into a merged Excel cell using Aspose.Cells HtmlString in C#
// Common Searches: Aspose.Cells C# embed base64 image in Excel cell with HtmlString | how to display a PNG image across merged cells using Aspose.Cells | set HtmlString property for a merged range in an Aspose.Cells workbook | C# create Excel file with embedded image using data URI and merge cells | Aspose.Cells example for inserting <img> tag into a cell then merging
// Tags: HtmlString image embedding | base64 PNG data URI | merged cells picture display | row and column sizing for embedded images | C# sample PNG generation

using System;
using System.IO;
using Aspose.Cells;

// The program creates a sample PNG if it does not exist, reads the file, converts it to a Base64 data URI, builds an <img> tag, assigns the tag to a cell's HtmlString property, merges a range so the picture spans the merged area, optionally adjusts row heights and column widths for visibility, and saves the workbook as an Excel file.
class Program
{
    static void Main()
    {
        // Path to the image that will be embedded.
        // If the file does not exist we create a simple red PNG on‑the‑fly.
        string imagePath = Path.Combine(Directory.GetCurrentDirectory(), "sample.png");
        EnsureSampleImageExists(imagePath);

        // Load the image bytes.
        byte[] imageBytes;
        try
        {
            imageBytes = File.ReadAllBytes(imagePath);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to read image file '{imagePath}': {ex.Message}");
            return;
        }

        // Convert image to Base64 string for embedding in HTML.
        string base64 = Convert.ToBase64String(imageBytes);
        string imgTag = $"<img src=\"data:image/png;base64,{base64}\"/>";

        // Create a new workbook and get the first worksheet.
        Workbook workbook = new Workbook();
        Worksheet sheet = workbook.Worksheets[0];

        // Set the HTML string (which contains the <img> tag) into a cell.
        // Aspose.Cells provides the HtmlString property on the Cell class.
        // The image will be rendered when the workbook is opened in Excel.
        Cell targetCell = sheet.Cells["A1"];
        targetCell.HtmlString = imgTag;

        // Merge a range that includes the target cell.
        // After merging, the HTML content (the picture) will be displayed
        // across the merged area.
        sheet.Cells.Merge(0, 0, 3, 3); // Merge A1:D4 (rows 0‑3, columns 0‑3)

        // Optional: adjust the row height and column width so the picture is visible.
        for (int i = 0; i < 4; i++)
        {
            sheet.Cells.SetRowHeight(i, 30);      // 30 points height
            sheet.Cells.SetColumnWidth(i, 20);   // 20 characters width
        }

        // Save the workbook.
        string outputPath = Path.Combine(Directory.GetCurrentDirectory(), "HtmlImageInCell.xlsx");
        try
        {
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to save workbook: {ex.Message}");
        }
    }

    /// <param name="path">Full file path for the sample image.</param>
    private static void EnsureSampleImageExists(string path)
    {
        if (File.Exists(path))
            return;

        try
        {
            // Base64 for a 1x1 red PNG.
            const string pngBase64 = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADUlEQVR4nGMAAQAABQABDQottAAAAABJRU5ErkJggg==";
            byte[] pngBytes = Convert.FromBase64String(pngBase64);
            File.WriteAllBytes(path, pngBytes);
            Console.WriteLine($"Created sample image at '{path}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to create sample image: {ex.Message}");
            throw;
        }
    }
}
