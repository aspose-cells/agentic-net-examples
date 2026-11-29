// Title: Add a left‑aligned current‑date footer to every worksheet in an existing Excel workbook using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set left footer with today's date for all sheets | How to programmatically add a date footer to each worksheet in an Excel file using .NET | Iterate through worksheets and apply left‑aligned footer with Aspose.Cells | C# example for adding a left footer to every worksheet in an existing workbook | Set page setup left footer to current date in Aspose.Cells workbook
// Tags: Aspose.Cells left footer current date | C# add left-aligned footer to Excel worksheets | page setup footer left alignment Aspose.Cells | iterate worksheets modify footer .NET | update existing Excel workbook footer programmatically

using System;
using Aspose.Cells;

namespace AddFooterToWorksheets
{
    // The sample loads an existing workbook, creates a date string in yyyy‑MM‑dd format, loops through all worksheets, and uses PageSetup.SetFooter(0, ...) to place the date as a left‑aligned footer before saving the modified file.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: AddFooterToWorksheets <inputWorkbookPath> <outputWorkbookPath>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            try
            {
                // Load the existing workbook
                Workbook workbook = new Workbook(inputPath);

                // Prepare the footer text (current date)
                string footerText = DateTime.Now.ToString("yyyy-MM-dd");

                // Iterate through all worksheets and set the left-aligned footer
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Section 0 = left footer, 1 = center, 2 = right
                    sheet.PageSetup.SetFooter(0, footerText);
                }

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Successfully added footer to all worksheets and saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
