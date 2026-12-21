// Title: Save a modified Excel workbook in its original format while preserving formatting and textures using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells save workbook with original file format and keep cell styles | How to detect original Excel format and reuse it when saving after modifications in Aspose.Cells | Preserve textures and formatting when saving a modified .xlsx with Aspose.Cells .NET | Aspose.Cells keep original workbook appearance after updating cells in C# | Save modified workbook to new file without losing conditional formatting Aspose.Cells
// Tags: original SaveFormat reuse Aspose.Cells | FileFormatUtil format detection C# | save workbook with same file extension Aspose.Cells | retain cell textures on save Aspose.Cells | C# modify worksheet and preserve styles Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// The example loads an existing Excel file, updates cell A1, detects the workbook's original format using FileFormatUtil, builds a new filename with a "_modified" suffix, and saves the workbook back in the same format, ensuring that all original formatting, styles, and textures are retained.
class Program
{
    static void Main(string[] args)
    {
        // Determine the input file path. If not supplied, use a default name.
        string inputPath = args.Length > 0 ? args[0] : "input.xlsx";

        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file not found at '{inputPath}'.");
            return;
        }

        try
        {
            // Load the workbook from the existing file.
            Workbook workbook = new Workbook(inputPath);

            // Example modification: change the value of cell A1 in the first worksheet.
            Worksheet firstSheet = workbook.Worksheets[0];
            firstSheet.Cells["A1"].PutValue("Modified by Aspose.Cells");

            // Detect the original file format.
            FileFormatInfo formatInfo = FileFormatUtil.DetectFileFormat(inputPath);
            // Convert LoadFormat to SaveFormat (the enum values align for supported formats).
            SaveFormat originalFormat = (SaveFormat)formatInfo.LoadFormat;

            // Build the output file name (preserving the original extension).
            string directory = Path.GetDirectoryName(inputPath) ?? "";
            string baseName = Path.GetFileNameWithoutExtension(inputPath);
            string extension = Path.GetExtension(inputPath);
            string outputPath = Path.Combine(directory, $"{baseName}_modified{extension}");

            // Ensure the output directory exists.
            if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
            {
                Directory.CreateDirectory(directory);
            }

            // Save the modified workbook, preserving formatting and textures.
            workbook.Save(outputPath, originalFormat);

            Console.WriteLine($"Workbook successfully saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
        }
    }
}
