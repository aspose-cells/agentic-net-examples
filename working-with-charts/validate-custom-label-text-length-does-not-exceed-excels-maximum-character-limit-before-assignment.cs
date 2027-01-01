// Title: C# example: Validate and truncate custom label text to Excel's 32,767‑character limit with Aspose.Cells
// Common Searches: c# aspnet truncate string to 32767 characters before writing to Excel cell using Aspose.Cells | how to check and limit label length when adding a comment in an Excel workbook with Aspose.Cells for .NET | read label text from file and ensure it fits Excel's maximum cell length in Aspose.Cells | Aspose.Cells .NET warning when cell text exceeds Excel's 32767 character limit | sample code to validate custom label length for Excel worksheets using Aspose.Cells
// Tags: validate label length Aspose.Cells | truncate cell text Aspose.Cells .NET | Excel maximum characters limit C# | read external label file Aspose.Cells | add comment with validated text Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace ValidateCustomLabelLength
{
    // The sample reads a label from a file (or generates a long string), checks if its length exceeds Excel's 32,767‑character limit, truncates it when necessary, assigns the validated text to a worksheet cell and a comment, and saves the workbook using Aspose.Cells for .NET.
    class Program
    {
        // Excel's maximum allowed characters for a cell (and most text objects) is 32,767.
        private const int ExcelMaxTextLength = 32767;

        static void Main(string[] args)
        {
            try
            {
                // Path to the output workbook
                string outputPath = "ValidatedLabelWorkbook.xlsx";

                // Example: read label text from an external file (if it exists)
                // If the file does not exist, we fall back to a generated long string.
                string labelText = GetLabelText("CustomLabel.txt");

                // Validate length before assigning
                if (labelText.Length > ExcelMaxTextLength)
                {
                    Console.WriteLine($"Warning: Label text length ({labelText.Length}) exceeds Excel's maximum of {ExcelMaxTextLength} characters.");
                    Console.WriteLine("The text will be truncated to fit the limit.");
                    labelText = labelText.Substring(0, ExcelMaxTextLength);
                }

                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Assign the validated label text to cell A1
                Cell targetCell = worksheet.Cells["A1"];
                targetCell.PutValue(labelText);

                // Optionally, add a comment to demonstrate another place where text can be stored
                Comment comment = worksheet.Comments[worksheet.Comments.Add("A1")];
                comment.Note = labelText;

                // Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{Path.GetFullPath(outputPath)}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }

        /// <param name="filePath">Path to the text file containing the label.</param>
        /// <returns>Label text.</returns>
        private static string GetLabelText(string filePath)
        {
            if (File.Exists(filePath))
            {
                try
                {
                    return File.ReadAllText(filePath);
                }
                catch (Exception readEx)
                {
                    Console.WriteLine($"Failed to read '{filePath}': {readEx.Message}");
                }
            }

            // Generate a sample long string (35,000 characters) for demonstration
            Console.WriteLine($"File '{filePath}' not found. Generating a sample long string for testing.");
            return new string('X', 35000);
        }
    }
}
