using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace WorksheetTimelineBatchRenderer
{
    class Program
    {
        /// <summary>
        /// Entry point of the application.
        /// Expects a single argument: the path to the source Excel workbook.
        /// Renders each worksheet to a separate PNG file named "Worksheet_{index}_{name}.png".
        /// </summary>
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: WorksheetTimelineBatchRenderer <inputWorkbookPath>");
                return;
            }

            string workbookPath = args[0];

            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: The file \"{workbookPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(workbookPath);

                // Prepare rendering options: PNG, one page per sheet, high resolution
                ImageOrPrintOptions renderOptions = new ImageOrPrintOptions
                {
                    ImageType = Aspose.Cells.Drawing.ImageType.Png,
                    OnePagePerSheet = true,
                    HorizontalResolution = 300,
                    VerticalResolution = 300
                };

                // Iterate through all worksheets
                for (int i = 0; i < workbook.Worksheets.Count; i++)
                {
                    Worksheet sheet = workbook.Worksheets[i];
                    string safeSheetName = MakeFileSystemSafeName(sheet.Name);
                    string outputFileName = $"Worksheet_{i + 1}_{safeSheetName}.png";

                    // Create a SheetRender for the current worksheet
                    SheetRender sheetRender = new SheetRender(sheet, renderOptions);

                    // Since OnePagePerSheet = true, there will be exactly one page (index 0)
                    // However, we still check PageCount for safety.
                    if (sheetRender.PageCount > 0)
                    {
                        // Render the first (and only) page to PNG file
                        sheetRender.ToImage(0, outputFileName);
                        Console.WriteLine($"Rendered worksheet \"{sheet.Name}\" to \"{outputFileName}\".");
                    }
                    else
                    {
                        Console.WriteLine($"Warning: Worksheet \"{sheet.Name}\" produced no pages and was skipped.");
                    }

                    // Dispose the renderer to free native resources promptly
                    sheetRender.Dispose();
                }

                Console.WriteLine("Batch rendering completed successfully.");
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
            char[] invalidChars = Path.GetInvalidFileNameChars();
            foreach (char c in invalidChars)
            {
                name = name.Replace(c, '_');
            }
            // Trim to a reasonable length to avoid path length issues
            const int maxLength = 50;
            if (name.Length > maxLength)
            {
                name = name.Substring(0, maxLength);
            }
            return name;
        }
    }
}