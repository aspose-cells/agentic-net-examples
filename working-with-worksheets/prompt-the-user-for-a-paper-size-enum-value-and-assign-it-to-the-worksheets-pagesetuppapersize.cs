using System;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Prompt the user for a paper size enum value.
            Console.WriteLine("Enter a paper size enum value (e.g., PaperA4, PaperA5, PaperLetter, PaperLegal, etc.):");
            string input = Console.ReadLine();

            if (string.IsNullOrWhiteSpace(input))
            {
                Console.WriteLine("No input provided. Exiting.");
                return;
            }

            // Try to parse the input to the PaperSizeType enum (case‑insensitive).
            if (!Enum.TryParse<PaperSizeType>(input.Trim(), true, out PaperSizeType paperSize))
            {
                Console.WriteLine($"Invalid paper size \"{input}\". Available values are:");
                foreach (var name in Enum.GetNames(typeof(PaperSizeType)))
                {
                    Console.WriteLine($"  {name}");
                }
                return;
            }

            // Create a new workbook and access the first worksheet.
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Assign the parsed paper size to the worksheet's PageSetup.
            worksheet.PageSetup.PaperSize = paperSize;

            // Inform the user of the successful assignment.
            Console.WriteLine($"Paper size set to {paperSize} for the first worksheet.");

            // Optionally add some content so the saved file is not empty.
            worksheet.Cells["A1"].PutValue("Demo of PaperSize setting");
            worksheet.Cells["A2"].PutValue($"PaperSize = {paperSize}");

            // Save the workbook to disk.
            string outputPath = "PaperSizeDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            // Report any unexpected errors.
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}