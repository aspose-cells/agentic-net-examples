// Title: How to rename a defined name from ReportData to SummaryData in an Excel workbook using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# rename defined name ReportData to SummaryData | change Excel named range text property with Aspose.Cells .NET | programmatically update a workbook's Name object using Aspose.Cells | C# code to modify a named range in an existing .xlsx file | Aspose.Cells example for renaming a workbook name reference
// Tags: rename defined name Aspose.Cells .NET | modify Name.Text property Excel | Aspose.Cells workbook Names collection update | C# change Excel named range programmatically | update named range reference Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsNameUpdate
{
    // The sample loads an Excel workbook with Aspose.Cells, retrieves the Name object named "ReportData" from the workbook's Names collection, changes its Text property to "SummaryData", and saves the updated workbook to a new file.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: AsposeCellsNameUpdate <input.xlsx> <output.xlsx>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            // Ensure the input file exists to avoid FileNotFoundException
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file not found: \"{inputPath}\"");
                return;
            }

            try
            {
                // Load the workbook from the specified file
                Workbook workbook = new Workbook(inputPath);

                // Retrieve the Name object named "ReportData" from the workbook's Names collection
                Name targetName = workbook.Worksheets.Names["ReportData"];

                if (targetName == null)
                {
                    Console.WriteLine("Name object \"ReportData\" was not found in the workbook.");
                    return;
                }

                // Change the Text property to the new name "SummaryData"
                targetName.Text = "SummaryData";

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\" with the name updated.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
