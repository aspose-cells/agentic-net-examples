// Title: Copy only cell formatting from O1:O5 to P1:P5 in a password‑protected XLSX workbook using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# copy cell style without values between ranges in a protected workbook | How to load an encrypted Excel file with a password and transfer formatting using Aspose.Cells .NET | Copy formatting only from O1:O5 to P1:P5 with Aspose.Cells LoadOptions password | C# example for copying range style while preserving data in a password‑protected XLSX | Using Aspose.Cells CopyStyle method on a workbook secured with a password
// Tags: Aspose.Cells CopyStyle API | load encrypted workbook with password Aspose.Cells | transfer range formatting C# | protected XLSX handling Aspose.Cells | range style copy Aspose.Cells .NET

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsFormattingCopy
{
    // The example loads a password‑protected XLSX workbook using LoadOptions, creates source (O1:O5) and destination (P1:P5) ranges on the first worksheet, copies only the formatting with the CopyStyle method, and saves the result to a new file.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the password‑protected workbook
            string inputPath = "protected.xlsx";
            // Password for the workbook
            string password = "myPassword";
            // Path for the output workbook
            string outputPath = "output.xlsx";

            // Verify that the input file exists to avoid FileNotFoundException
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file not found: '{inputPath}'.");
                return;
            }

            try
            {
                // Set load options with the password
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx)
                {
                    Password = password
                };

                // Load the workbook using the load options
                Workbook workbook = new Workbook(inputPath, loadOptions);

                // Access the first worksheet (adjust index if needed)
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Define source and destination ranges
                // Source: O1:O5
                Aspose.Cells.Range sourceRange = cells.CreateRange("O1:O5");
                // Destination: P1:P5
                Aspose.Cells.Range destRange = cells.CreateRange("P1:P5");

                // Copy only the formatting (style) from source to destination
                destRange.CopyStyle(sourceRange);

                // Save the modified workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Formatting copied successfully. Output saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Output any errors that occur during processing
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
