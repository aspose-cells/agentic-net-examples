using System;
using System.IO;
using Aspose.Cells;

namespace LoadFirstThreeSheetsDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the source Excel file. Adjust the path as needed.
            string sourceFile = "input.xlsx";

            // Path for the output file that will contain only the first three worksheets.
            string outputFile = "output_first_three_sheets.xlsx";

            // Verify that the source file exists.
            if (!File.Exists(sourceFile))
            {
                Console.WriteLine($"Error: The file \"{sourceFile}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook without specifying sheet limits (LoadOptions does not support StartSheetIndex/SheetCount).
                Workbook workbook = new Workbook(sourceFile);

                // Determine how many sheets to keep (maximum three).
                int sheetsToKeep = Math.Min(3, workbook.Worksheets.Count);

                // Remove any sheets beyond the first three.
                while (workbook.Worksheets.Count > sheetsToKeep)
                {
                    // Remove at the index equal to the number of sheets we want to keep.
                    workbook.Worksheets.RemoveAt(sheetsToKeep);
                }

                // Report how many worksheets were retained.
                Console.WriteLine($"Workbook loaded. Worksheets retained: {workbook.Worksheets.Count}");

                // List the names of the retained worksheets.
                for (int i = 0; i < workbook.Worksheets.Count; i++)
                {
                    Console.WriteLine($"  Sheet {i + 1}: {workbook.Worksheets[i].Name}");
                }

                // Save the workbook containing only the first three sheets.
                workbook.Save(outputFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputFile}\" containing only the first three sheets.");
            }
            catch (Exception ex)
            {
                // Output detailed error information.
                Console.WriteLine("An exception occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}