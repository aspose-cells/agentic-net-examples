using System;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];
            PageSetup pageSetup = worksheet.PageSetup;

            // Define the sequence of paper sizes
            PaperSizeType[] paperSizes = new PaperSizeType[]
            {
                PaperSizeType.PaperA3,
                PaperSizeType.PaperA4,
                PaperSizeType.PaperLetter
            };

            // Apply each paper size sequentially and record it
            for (int i = 0; i < paperSizes.Length; i++)
            {
                pageSetup.PaperSize = paperSizes[i];
                Console.WriteLine($"Step {i + 1}: Paper size set to {paperSizes[i]}");

                // Record the size in the worksheet for verification
                string cellAddress = $"A{i + 1}";
                worksheet.Cells[cellAddress].PutValue($"Paper size {i + 1}: {paperSizes[i]}");
            }

            // Save the workbook to demonstrate the final state
            string outputPath = "PaperSizeSequence.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to \"{outputPath}\"");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}