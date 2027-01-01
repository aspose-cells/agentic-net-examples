// Title: Set a uniform row height for all rows in an Excel worksheet using Aspose.Cells Cells.StandardHeight in C#
// Common Searches: how to set a default row height for an entire worksheet with Aspose.Cells in C# | Aspose.Cells C# set same row height for all rows in an existing XLSX file | using Cells.StandardHeight property to change row height globally in a workbook | C# example to apply uniform row height to every row in Excel using Aspose | adjust row height for all rows in Aspose.Cells workbook programmatically
// Tags: Aspose.Cells set worksheet default row height | Cells.StandardHeight property C# | uniform row height Excel Aspose.Cells | global row height adjustment XLSX C# | programmatic row height change Aspose

using System;
using System.IO;
using Aspose.Cells;

namespace ApplyUniformRowHeight
{
    // The sample loads an existing XLSX workbook, accesses the first worksheet, assigns a uniform height of 20 points to all rows via the worksheet.Cells.StandardHeight property, and saves the modified file, demonstrating file existence checks and exception handling in C#.
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output file paths.
            // Adjust these paths as needed for your environment.
            string inputPath = "input.xlsx";
            string outputPath = "output_uniform_row_height.xlsx";

            // Verify that the input file exists.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook from the specified file.
                Workbook workbook = new Workbook(inputPath);

                // Access the first worksheet (index 0). You can change the index or name as required.
                Worksheet worksheet = workbook.Worksheets[0];

                // Set a uniform row height (in points) for all rows in the worksheet.
                // This uses the Cells.StandardHeight property, which defines the default height for rows.
                // Example height: 20 points.
                double uniformHeight = 20.0;
                worksheet.Cells.StandardHeight = uniformHeight;

                // Optional: Verify that the property was set correctly.
                Console.WriteLine($"Uniform row height set to {worksheet.Cells.StandardHeight} points for worksheet \"{worksheet.Name}\".");

                // Save the modified workbook to the output file.
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Catch any exceptions that occur during processing and display an error message.
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
