// Title: How to set a specific Excel column width in pixels using Aspose.Cells Cells.SetColumnWidthPixel in C#
// Common Searches: C# Aspose.Cells set column width in pixels for column A | Using Cells.SetColumnWidthPixel to define exact pixel width in an Excel worksheet | Adjust Excel column width by pixel value with Aspose.Cells .NET API | Set column width to 120 pixels programmatically in C# using Aspose.Cells | How to change column size in pixels when generating XLSX with Aspose.Cells
// Tags: Aspose.Cells SetColumnWidthPixel C# | Excel column width pixel precision | set column A width pixels | C# adjust column width by pixels | programmatic column width pixel value

using System;
using System.IO;
using Aspose.Cells;

namespace SetColumnWidthPixelDemo
{
    // The example loads an existing workbook (or creates a new one), accesses the first worksheet, and uses Cells.SetColumnWidthPixel to set column A (index 0) to a width of 120 pixels before saving the workbook, with error handling for any exceptions.
    class Program
    {
        static void Main(string[] args)
        {
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            try
            {
                // Load existing workbook or create a new one if the file is missing.
                Workbook workbook;
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    workbook = new Workbook();
                    workbook.Save(inputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Input file not found. Created a new workbook at \"{inputPath}\".");
                }

                // Access the first worksheet.
                Worksheet worksheet = workbook.Worksheets[0];

                // Set column width in pixels (column A).
                int columnIndex = 0;   // Column A (zero‑based)
                int pixelWidth = 120;  // Desired width
                worksheet.Cells.SetColumnWidthPixel(columnIndex, pixelWidth);
                Console.WriteLine($"Column {(char)('A' + columnIndex)} width set to {pixelWidth} pixels.");

                // Save the modified workbook.
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
