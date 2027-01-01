// Title: How to use Aspose.Cells for .NET to apply an AutoFilter on column AJ and display rows with values greater than 500
// Common Searches: Aspose.Cells C# filter rows where column AJ value is greater than 500 | Set AutoFilter range and numeric criteria in an Excel file using Aspose.Cells for .NET | C# code to apply AutoFilter to a specific column and refresh the worksheet with Aspose.Cells | Create a sample workbook and apply a numeric AutoFilter on column AJ in Aspose.Cells | Save a filtered Excel file after applying AutoFilter in Aspose.Cells C#
// Tags: Aspose.Cells AutoFilter numeric column | C# set AutoFilter range Excel | filter rows greater than 500 Aspose.Cells | refresh AutoFilter worksheet C# | save filtered workbook Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace AutoFilterExample
{
    // The example loads an existing workbook or creates a sample one, defines an AutoFilter range covering column AJ from the header to the last used row, applies a numeric filter to show only rows where the AJ value exceeds 500, refreshes the filter, and saves the filtered workbook as a new file.
    class Program
    {
        static void Main(string[] args)
        {
            const string inputPath = "Input.xlsx";
            const string outputPath = "Filtered_Output.xlsx";

            try
            {
                // Load workbook or create a sample one if the input file is missing.
                Workbook workbook;
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                else
                {
                    Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a sample workbook.");
                    workbook = new Workbook();
                    Worksheet ws = workbook.Worksheets[0];
                    ws.Name = "Data";

                    // Header in AJ1
                    ws.Cells["AJ1"].PutValue("Amount");

                    // Sample numeric values in AJ2‑AJ11
                    for (int row = 2; row <= 11; row++)
                    {
                        ws.Cells[row - 1, 35].PutValue(row * 150); // 150, 300, … 1500
                    }

                    workbook.Save(inputPath);
                    Console.WriteLine($"Sample workbook saved to \"{inputPath}\".");
                }

                Worksheet worksheet = workbook.Worksheets[0];

                // Determine the last used row (zero‑based). Ensure at least the header row exists.
                int lastRow = worksheet.Cells.MaxDataRow;
                if (lastRow < 0) lastRow = 0;

                // Set AutoFilter range from AJ1 to the last used row.
                string filterRange = $"AJ1:AJ{lastRow + 1}";
                worksheet.AutoFilter.Range = filterRange;
                Console.WriteLine($"AutoFilter range set to \"{filterRange}\".");

                const int ajColumnIndex = 35; // AJ column (zero‑based)

                // Apply filter to show rows where the value is greater than 500.
                // Using the criteria string format works for numeric comparisons.
                worksheet.AutoFilter.Filter(ajColumnIndex, ">500");
                Console.WriteLine("Applied filter: values greater than 500.");

                // Refresh to apply the filter.
                worksheet.AutoFilter.Refresh();

                // Save the filtered workbook.
                workbook.Save(outputPath);
                Console.WriteLine($"Filtered workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while applying the AutoFilter:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
