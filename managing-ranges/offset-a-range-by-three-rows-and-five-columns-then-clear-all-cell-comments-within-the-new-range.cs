// Title: Offset a range by 3 rows and 5 columns and clear all comments using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# offset a range by rows and columns then clear comments | GetOffset example to move an Excel range and delete its comments in .NET | How to clear cell comments in a shifted range with Aspose.Cells API | C# code to shift a range and remove all comments in the new area | Aspose.Cells clear comments after applying GetOffset to a range
// Tags: GetOffset method Aspose.Cells | ClearComments API Aspose.Cells | offset range clear comments .NET | Excel range shift Aspose.Cells | remove cell comments C# Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// The sample loads an Excel workbook, creates a range (A1:C3) on the first worksheet, offsets the range by three rows and five columns using the GetOffset method, clears all comments within the offset range with ClearComments, and saves the result to a new file.
class Program
{
    static void Main(string[] args)
    {
        // Paths to the input and output Excel files.
        string inputPath = "input.xlsx";
        string outputPath = "output.xlsx";

        try
        {
            // Verify that the input file exists.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file not found: {inputPath}");
                return;
            }

            // Load the workbook from the input file.
            Workbook workbook = new Workbook(inputPath);

            // Access the first worksheet (index 0).
            Worksheet worksheet = workbook.Worksheets[0];

            // Define the original range (e.g., A1:C3).
            var originalRange = worksheet.Cells.CreateRange("A1:C3");

            // Offset the range by 3 rows (down) and 5 columns (right) using GetOffset.
            var offsetRange = originalRange.GetOffset(3, 5);

            // Clear all comments within the offset range.
            offsetRange.ClearComments();

            // Ensure the output directory exists.
            string outputDir = Path.GetDirectoryName(outputPath);
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                Directory.CreateDirectory(outputDir);

            // Save the modified workbook to the output file.
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Successfully cleared comments in the offset range and saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            // Output any errors that occur during processing.
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
