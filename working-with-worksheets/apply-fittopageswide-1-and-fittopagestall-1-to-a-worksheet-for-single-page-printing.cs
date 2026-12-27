using System;
using System.IO;
using Aspose.Cells;
using AsposeRange = Aspose.Cells.Range;

class Program
{
    static void Main(string[] args)
    {
        // Determine input and output file paths
        string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
        string outputPath = "output_single_page.xlsx";

        Workbook workbook = null;

        try
        {
            // Load existing workbook if the file exists; otherwise create a sample workbook
            if (File.Exists(inputPath))
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
            }
            else
            {
                workbook = new Workbook();
                Worksheet ws = workbook.Worksheets[0];
                ws.Name = "SampleData";

                // Populate sample data
                for (int row = 0; row < 50; row++)
                {
                    for (int col = 0; col < 10; col++)
                    {
                        ws.Cells[row, col].PutValue($"R{row + 1}C{col + 1}");
                    }
                }

                Console.WriteLine($"Input file \"{inputPath}\" not found. Created a new workbook with sample data.");
            }

            // Access the first worksheet
            Worksheet worksheet = workbook.Worksheets[0];

            // Apply single‑page printing settings
            PageSetup pageSetup = worksheet.PageSetup;
            pageSetup.FitToPagesWide = 1;   // Fit all columns on one page
            pageSetup.FitToPagesTall = 1;   // Fit all rows on one page

            // Define a print area that covers the used range
            AsposeRange usedRange = worksheet.Cells.MaxDisplayRange;
            string startCell = CellsHelper.CellIndexToName(usedRange.FirstRow, usedRange.FirstColumn);
            string endCell = CellsHelper.CellIndexToName(
                usedRange.FirstRow + usedRange.RowCount - 1,
                usedRange.FirstColumn + usedRange.ColumnCount - 1);
            string printArea = $"{startCell}:{endCell}";
            pageSetup.PrintArea = printArea;

            Console.WriteLine($"Set FitToPagesWide = 1 and FitToPagesTall = 1 for worksheet \"{worksheet.Name}\".");
            Console.WriteLine($"Print area set to \"{printArea}\".");

            // Save the modified workbook
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("An error occurred while processing the workbook:");
            Console.Error.WriteLine(ex.Message);
            Console.Error.WriteLine(ex.StackTrace);
        }
        finally
        {
            // Dispose the workbook if it implements IDisposable
            if (workbook is IDisposable disposable)
            {
                disposable.Dispose();
            }
        }
    }
}