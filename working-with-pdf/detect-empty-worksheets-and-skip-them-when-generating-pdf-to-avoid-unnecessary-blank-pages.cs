using System;
using System.IO;
using Aspose.Cells;

namespace DetectEmptyWorksheetsAndSkipPdf
{
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths (adjust as needed)
            string inputFile = "input.xlsx";
            string outputFile = "output.pdf";

            // Verify input file exists
            if (!File.Exists(inputFile))
            {
                Console.WriteLine($"Error: Input file \"{inputFile}\" does not exist.");
                return;
            }

            try
            {
                // Load the source workbook
                Workbook sourceWorkbook = new Workbook(inputFile);

                // Create a new empty workbook that will contain only non‑empty sheets
                Workbook filteredWorkbook = new Workbook();

                // Remove the default sheet that is created with a new Workbook instance
                filteredWorkbook.Worksheets.RemoveAt(0);

                // Iterate through each worksheet in the source workbook
                for (int i = 0; i < sourceWorkbook.Worksheets.Count; i++)
                {
                    Worksheet ws = sourceWorkbook.Worksheets[i];

                    // Determine if the worksheet is empty.
                    // MaxDataRow and MaxDataColumn return -1 when there is no data.
                    bool isEmpty = ws.Cells.MaxDataRow == -1 && ws.Cells.MaxDataColumn == -1;

                    if (isEmpty)
                    {
                        Console.WriteLine($"Skipping empty worksheet: \"{ws.Name}\"");
                        continue; // Skip empty sheets
                    }

                    // Copy the non‑empty worksheet into the filtered workbook
                    int newIndex = filteredWorkbook.Worksheets.AddCopy(i);
                    Worksheet copiedWs = filteredWorkbook.Worksheets[newIndex];
                    copiedWs.Name = ws.Name; // Preserve original name

                    Console.WriteLine($"Added worksheet: \"{ws.Name}\"");
                }

                // If all worksheets were empty, inform the user and exit
                if (filteredWorkbook.Worksheets.Count == 0)
                {
                    Console.WriteLine("All worksheets are empty. No PDF will be generated.");
                    return;
                }

                // Configure PDF save options
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // One page per sheet makes the output easier to verify
                    OnePagePerSheet = true
                };

                // Save the filtered workbook as PDF
                filteredWorkbook.Save(outputFile, pdfOptions);

                Console.WriteLine($"PDF generated successfully: \"{outputFile}\"");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}