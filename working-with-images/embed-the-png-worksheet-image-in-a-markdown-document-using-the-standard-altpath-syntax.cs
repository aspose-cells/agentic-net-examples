using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing;   // Required for ImageType enum

namespace AsposeCellsMarkdownEmbed
{
    class Program
    {
        static void Main(string[] args)
        {
            // Define file names
            const string workbookFile = "SampleWorkbook.xlsx";
            const string imageFile = "WorksheetImage.png";
            const string markdownFile = "Worksheet.md";

            try
            {
                // -----------------------------------------------------------------
                // 1. Create a workbook and populate it with sample data
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "DemoSheet";

                // Add some sample data
                for (int row = 0; row < 10; row++)
                {
                    for (int col = 0; col < 5; col++)
                    {
                        sheet.Cells[row, col].PutValue($"R{row + 1}C{col + 1}");
                    }
                }

                // Save the workbook (optional, useful for verification)
                workbook.Save(workbookFile);

                // -----------------------------------------------------------------
                // 2. Render the first page of the worksheet to a PNG image
                // -----------------------------------------------------------------
                ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Png,   // Explicitly set PNG format
                    Transparent = false          // Ensure background is white
                };

                SheetRender renderer = new SheetRender(sheet, imgOptions);
                int pageIndex = 0; // first page (zero‑based)

                // Render to file
                renderer.ToImage(pageIndex, imageFile);
                Console.WriteLine($"Worksheet rendered to image: {Path.GetFullPath(imageFile)}");

                // -----------------------------------------------------------------
                // 3. Create a Markdown document that embeds the PNG image
                // -----------------------------------------------------------------
                // Use a relative path so the markdown works when both files are in the same folder
                string markdownContent = $"![Worksheet Image]({Path.GetFileName(imageFile)}){Environment.NewLine}";

                File.WriteAllText(markdownFile, markdownContent);
                Console.WriteLine($"Markdown file created: {Path.GetFullPath(markdownFile)}");
                Console.WriteLine("Markdown content:");
                Console.WriteLine(markdownContent);
            }
            catch (Exception ex)
            {
                // Report any failure – do not hide errors
                Console.Error.WriteLine("An error occurred:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
                Environment.Exit(1);
            }
        }
    }
}