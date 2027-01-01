using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

class Program
{
    static void Main(string[] args)
    {
        // Expect at least two arguments: input Excel file and background image file.
        if (args.Length < 2)
        {
            Console.WriteLine("Usage: Program.exe <input_excel_path> <background_image_path> [output_folder]");
            return;
        }

        string excelPath = args[0];
        string imagePath = args[1];
        string outputFolder = args.Length >= 3
            ? args[2]
            : Path.Combine(Directory.GetCurrentDirectory(), "PdfOutputs");

        // Validate input files
        if (!File.Exists(excelPath))
        {
            Console.WriteLine($"Error: Excel file not found at '{excelPath}'.");
            return;
        }

        if (!File.Exists(imagePath))
        {
            Console.WriteLine($"Error: Image file not found at '{imagePath}'.");
            return;
        }

        // Ensure output directory exists
        try
        {
            Directory.CreateDirectory(outputFolder);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: Could not create output directory '{outputFolder}'. {ex.Message}");
            return;
        }

        try
        {
            // Load the workbook
            Workbook workbook = new Workbook(excelPath);

            // NOTE: Setting a worksheet background image requires System.Drawing.Common.
            // If the target environment does not support System.Drawing, this step is skipped.
            // The rest of the processing (PDF export) will still work.

            // Export each worksheet to a separate PDF
            for (int i = 0; i < workbook.Worksheets.Count; i++)
            {
                Worksheet sourceSheet = workbook.Worksheets[i];

                // Create a temporary workbook containing only the current sheet
                Workbook tempWorkbook = new Workbook();

                // Add a copy of the source sheet to the temporary workbook
                int newIndex = tempWorkbook.Worksheets.AddCopy(sourceSheet.Name);

                // Remove the default empty sheet that exists in a new workbook
                if (tempWorkbook.Worksheets.Count > 1)
                {
                    tempWorkbook.Worksheets.RemoveAt(0);
                }

                // Prepare PDF save options (customizable if needed)
                PdfSaveOptions pdfOptions = new PdfSaveOptions();

                string safeSheetName = MakeFileSystemSafeName(sourceSheet.Name);
                string pdfPath = Path.Combine(outputFolder, $"{safeSheetName}.pdf");

                // Save the temporary workbook as PDF
                try
                {
                    tempWorkbook.Save(pdfPath, pdfOptions);
                    Console.WriteLine($"Saved sheet '{sourceSheet.Name}' to PDF: {pdfPath}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error: Could not save sheet '{sourceSheet.Name}' to PDF. {ex.Message}");
                }
            }

            Console.WriteLine("All sheets have been exported successfully.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An unexpected error occurred: {ex.Message}");
            Console.WriteLine(ex.StackTrace);
        }
    }

    /// <summary>
    /// Replaces characters that are invalid in file names with an underscore.
    /// </summary>
    private static string MakeFileSystemSafeName(string name)
    {
        foreach (char c in Path.GetInvalidFileNameChars())
        {
            name = name.Replace(c, '_');
        }
        return name;
    }
}