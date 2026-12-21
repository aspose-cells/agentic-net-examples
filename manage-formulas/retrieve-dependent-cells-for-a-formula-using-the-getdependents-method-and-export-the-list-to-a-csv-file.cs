// Title: How to retrieve dependent cells of a formula and export them to a CSV file using Aspose.Cells in C#
// Common Searches: C# Aspose.Cells get cells that depend on a specific address and save to CSV | Export formula dependent cells to a CSV file with Aspose.Cells | Example of GetDependents(true) in Aspose.Cells for C# projects | Write dependent cell addresses to a CSV using Aspose.Cells API | List all cells referencing A1 in an Excel workbook with Aspose.Cells
// Tags: Aspose.Cells GetDependents method usage | export dependent cell addresses to CSV | retrieve formula dependents C# | write cell list to CSV Aspose.Cells | list dependent cells for specific address | handle missing workbook file Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace DependentCellsExport
{
    // The sample loads an input.xlsx workbook, selects the first worksheet, obtains every cell that depends on cell A1 via GetDependents(true), creates the output directory if needed, and writes each dependent cell's address to a dependents.csv file with a header. It also handles missing input files and empty dependent lists.
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths (adjust as needed)
            string inputFile = "input.xlsx";
            string outputCsv = "dependents.csv";

            try
            {
                // Verify that the input workbook exists
                if (!File.Exists(inputFile))
                {
                    Console.WriteLine($"Error: Input file \"{inputFile}\" not found.");
                    return;
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputFile);

                // Use the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // Cell whose dependents we want to retrieve
                string targetAddress = "A1";
                Cell targetCell = worksheet.Cells[targetAddress];

                // Retrieve dependent cells (true = get all dependents)
                Cell[] dependentCells = targetCell.GetDependents(true);

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputCsv));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Write dependent cell addresses to CSV
                using (StreamWriter writer = new StreamWriter(outputCsv, false))
                {
                    writer.WriteLine("DependentCellAddress");

                    if (dependentCells != null && dependentCells.Length > 0)
                    {
                        foreach (Cell dep in dependentCells)
                        {
                            writer.WriteLine(dep.Name);
                        }
                    }
                    else
                    {
                        writer.WriteLine("None");
                    }
                }

                Console.WriteLine($"Dependent cells for {targetAddress} have been exported to \"{outputCsv}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
