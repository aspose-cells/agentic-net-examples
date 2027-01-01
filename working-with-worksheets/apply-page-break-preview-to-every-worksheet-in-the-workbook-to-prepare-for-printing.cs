using System;
using Aspose.Cells;

namespace AsposeCellsPageBreakPreview
{
    class Program
    {
        static void Main(string[] args)
        {
            // Expect two arguments: input workbook path and output workbook path
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: AsposeCellsPageBreakPreview <input-file> <output-file>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            try
            {
                // Load the workbook from the specified file
                Workbook workbook = new Workbook(inputPath);

                // Apply Page Break Preview to every worksheet
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    sheet.IsPageBreakPreview = true;
                }

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved with Page Break Preview applied to all worksheets: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}