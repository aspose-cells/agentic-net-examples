// Title: C# – Load an Excel workbook with Aspose.Cells and keep only worksheets whose names match the pattern Q[0-9]+ using LoadOptions and regex
// Common Searches: how to load only worksheets that match a regex pattern with Aspose.Cells in C# | Aspose.Cells C# load workbook and retain sheets whose names start with Q followed by numbers | filter Excel worksheets by name using LoadOptions and regular expressions in .NET | remove non‑matching worksheets after loading a workbook with Aspose.Cells | save a filtered Excel file after excluding sheets that don't meet a naming pattern
// Tags: Aspose.Cells LoadOptions worksheet name regex filtering | C# filter Excel worksheets by name pattern | load workbook with selective worksheets Aspose.Cells | remove non‑matching sheets programmatically C# | save filtered workbook as Xlsx using Aspose.Cells

using System;
using System.IO;
using System.Text.RegularExpressions;
using Aspose.Cells;

namespace LoadFilteredWorksheetsDemo
{
    // The example loads an Excel workbook, uses a regular expression ^Q[0-9]+$ to identify worksheets whose names start with "Q" followed by digits, removes all other sheets, and saves the resulting workbook as filtered_output.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the input workbook path.
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";

            // Verify that the input file exists before attempting to load it.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: The file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook without any filter.
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx);
                Workbook workbook = new Workbook(inputPath, loadOptions);

                // Define the worksheet name pattern.
                string pattern = @"^Q[0-9]+$";
                Regex regex = new Regex(pattern, RegexOptions.Compiled);

                // Collect indexes of worksheets that do NOT match the pattern.
                var indexesToRemove = new System.Collections.Generic.List<int>();
                for (int i = 0; i < workbook.Worksheets.Count; i++)
                {
                    Worksheet sheet = workbook.Worksheets[i];
                    if (!regex.IsMatch(sheet.Name))
                    {
                        indexesToRemove.Add(i);
                    }
                }

                // Remove non‑matching worksheets in reverse order to keep indexes valid.
                for (int i = indexesToRemove.Count - 1; i >= 0; i--)
                {
                    workbook.Worksheets.RemoveAt(indexesToRemove[i]);
                }

                // Output the names of the worksheets that remain.
                Console.WriteLine("Worksheets loaded (matching pattern \"Q[0-9]+\"):");
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Console.WriteLine($"- {sheet.Name}");
                }

                // Prepare the output path for the filtered workbook.
                string outputPath = Path.Combine(
                    Path.GetDirectoryName(inputPath) ?? Environment.CurrentDirectory,
                    "filtered_output.xlsx");

                // Ensure the output directory exists.
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the filtered workbook.
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Filtered workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An exception occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
