using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Input Excel file and output PDF file can be passed as command‑line arguments.
        // If not supplied, default file names are used.
        string inputPath = "input.xlsx";
        string outputPath = "output.pdf";

        if (args.Length >= 1)
            inputPath = args[0];
        if (args.Length >= 2)
            outputPath = args[1];

        // Verify that the input file exists before attempting to load it.
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: The input file \"{inputPath}\" does not exist.");
            return;
        }

        try
        {
            // Load the workbook from the Excel file.
            using (Workbook workbook = new Workbook(inputPath))
            {
                // ------------------------------------------------------------
                // 1.  Read and display existing page breaks for each worksheet.
                // ------------------------------------------------------------
                for (int i = 0; i < workbook.Worksheets.Count; i++)
                {
                    Worksheet ws = workbook.Worksheets[i];
                    Console.WriteLine($"Worksheet {i} – \"{ws.Name}\":");

                    // Horizontal page breaks
                    HorizontalPageBreakCollection hBreaks = ws.HorizontalPageBreaks;
                    Console.WriteLine($"  Horizontal page breaks ({hBreaks.Count}):");
                    foreach (HorizontalPageBreak hpb in hBreaks)
                    {
                        Console.WriteLine($"    Row: {hpb.Row}");
                    }

                    // Vertical page breaks
                    VerticalPageBreakCollection vBreaks = ws.VerticalPageBreaks;
                    Console.WriteLine($"  Vertical page breaks ({vBreaks.Count}):");
                    foreach (VerticalPageBreak vpb in vBreaks)
                    {
                        Console.WriteLine($"    Column: {vpb.Column}, StartRow: {vpb.StartRow}, EndRow: {vpb.EndRow}");
                    }
                }

                // ------------------------------------------------------------
                // 2.  (Optional) Add a new page break to demonstrate that the PDF
                //     will honour the updated pagination.
                // ------------------------------------------------------------
                Worksheet firstSheet = workbook.Worksheets[0];
                // Add a horizontal page break after row 20.
                firstSheet.HorizontalPageBreaks.Add(20);
                Console.WriteLine("Added a horizontal page break at row 20 in the first worksheet.");

                // ------------------------------------------------------------
                // 3.  Save the workbook as PDF while preserving the Excel page breaks.
                // ------------------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Do NOT force one page per sheet; let Aspose.Cells use the existing
                    // page‑break layout from the workbook.
                    OnePagePerSheet = false
                };

                // Correct overload: Save(string fileName, SaveOptions saveOptions)
                workbook.Save(outputPath, pdfOptions);
                Console.WriteLine($"PDF successfully saved to \"{outputPath}\".");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}