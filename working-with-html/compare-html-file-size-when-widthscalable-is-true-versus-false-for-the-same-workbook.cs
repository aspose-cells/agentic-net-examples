// Title: Compare HTML export file sizes with WidthScalable true versus false using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# compare HTML output size with WidthScalable enabled | measure difference in HTML file size when using HtmlSaveOptions WidthScalable true | C# Aspose.Cells HTML export size impact of WidthScalable setting | determine if WidthScalable increases HTML file size in Aspose.Cells | sample code to save workbook to HTML with and without scalable width
// Tags: HtmlSaveOptions WidthScalable true | HtmlSaveOptions WidthScalable false | Aspose.Cells HTML export size comparison | C# workbook to HTML conversion | HTML file size analysis Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// The example creates a workbook with 200 rows and 15 columns of random data, saves it twice to HTML using HtmlSaveOptions with WidthScalable set to true and false, then reads the generated files' byte lengths and prints a side‑by‑side size comparison.
class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Create a sample workbook with enough data to make the HTML size noticeable
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Populate 200 rows × 15 columns with random data
            Random rnd = new Random();
            for (int row = 0; row < 200; row++)
            {
                for (int col = 0; col < 15; col++)
                {
                    // Mix numbers, dates and strings
                    int choice = rnd.Next(3);
                    if (choice == 0)
                        sheet.Cells[row, col].PutValue(rnd.Next(1000));
                    else if (choice == 1)
                        sheet.Cells[row, col].PutValue(DateTime.Now.AddDays(-rnd.Next(365)));
                    else
                        sheet.Cells[row, col].PutValue($"R{row + 1}C{col + 1}");
                }
            }

            // -----------------------------------------------------------------
            // 2. Define two Html save options – one with WidthScalable = true,
            //    the other with WidthScalable = false.
            // -----------------------------------------------------------------
            string outputDir = Path.Combine(Directory.GetCurrentDirectory(), "HtmlOutput");
            Directory.CreateDirectory(outputDir);

            string fileScalable = Path.Combine(outputDir, "Workbook_WidthScalable_True.html");
            string fileNonScalable = Path.Combine(outputDir, "Workbook_WidthScalable_False.html");

            // Options for WidthScalable = true
            HtmlSaveOptions optionsScalable = new HtmlSaveOptions();
            optionsScalable.WidthScalable = true;               // property under test
            optionsScalable.ExportHiddenWorksheet = true;       // keep other defaults consistent
            optionsScalable.ExportActiveWorksheetOnly = false; // export whole workbook

            // Options for WidthScalable = false
            HtmlSaveOptions optionsNonScalable = new HtmlSaveOptions();
            optionsNonScalable.WidthScalable = false;
            optionsNonScalable.ExportHiddenWorksheet = true;
            optionsNonScalable.ExportActiveWorksheetOnly = false;

            // -----------------------------------------------------------------
            // 3. Save the workbook twice using the two different option sets
            // -----------------------------------------------------------------
            workbook.Save(fileScalable, optionsScalable);
            workbook.Save(fileNonScalable, optionsNonScalable);

            // -----------------------------------------------------------------
            // 4. Compare file sizes
            // -----------------------------------------------------------------
            long sizeScalable = new FileInfo(fileScalable).Length;
            long sizeNonScalable = new FileInfo(fileNonScalable).Length;

            Console.WriteLine("HTML export size comparison:");
            Console.WriteLine($"  WidthScalable = true  : {sizeScalable:N0} bytes");
            Console.WriteLine($"  WidthScalable = false : {sizeNonScalable:N0} bytes");

            if (sizeScalable > sizeNonScalable)
            {
                Console.WriteLine($"  The scalable version is larger by {sizeScalable - sizeNonScalable:N0} bytes.");
            }
            else if (sizeScalable < sizeNonScalable)
            {
                Console.WriteLine($"  The non‑scalable version is larger by {sizeNonScalable - sizeScalable:N0} bytes.");
            }
            else
            {
                Console.WriteLine("  Both files have the same size.");
            }

            Console.WriteLine();
            Console.WriteLine("Files have been saved to:");
            Console.WriteLine($"  {fileScalable}");
            Console.WriteLine($"  {fileNonScalable}");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
