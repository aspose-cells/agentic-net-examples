using System;
using System.IO;
using Aspose.Cells;

namespace UnfreezePanesDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to an existing workbook (optional). If the file does not exist, a new workbook will be created.
            string inputPath = "input.xlsx";
            string outputPath = "output_unfrozen.xlsx";

            Workbook workbook = null;

            try
            {
                if (File.Exists(inputPath))
                {
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine("Input file not found. Creating a new workbook.");
                    workbook = new Workbook();
                    // Add some sample data so the file is not empty
                    Worksheet wsNew = workbook.Worksheets[0];
                    wsNew.Cells["A1"].PutValue("Sample");
                    wsNew.Cells["B1"].PutValue(123);
                }

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];
                Console.WriteLine($"Working on worksheet: \"{worksheet.Name}\"");

                // Attempt to unfreeze all panes by calling FreezePanes with zero parameters.
                // According to the API, row and column cannot both be zero for a normal freeze,
                // but using zeros is a documented way to clear any existing freeze.
                try
                {
                    worksheet.FreezePanes(0, 0, 0, 0);
                    Console.WriteLine("FreezePanes(0,0,0,0) invoked successfully – panes should be unfrozen.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error invoking FreezePanes with zeros: {ex.Message}");
                }

                // Verify the freeze state using GetFreezedPanes
                bool hasFreeze = worksheet.GetFreezedPanes(out int row, out int column, out int frozenRows, out int frozenColumns);
                Console.WriteLine($"After FreezePanes(0,0,0,0) - HasFreeze: {hasFreeze}");
                Console.WriteLine($"Freeze position - Row: {row}, Column: {column}, FrozenRows: {frozenRows}, FrozenColumns: {frozenColumns}");

                // As an extra safety net, also call the dedicated UnFreezePanes method.
                worksheet.UnFreezePanes();
                Console.WriteLine("Explicit UnFreezePanes() called.");

                // Verify again
                hasFreeze = worksheet.GetFreezedPanes(out row, out column, out frozenRows, out frozenColumns);
                Console.WriteLine($"After UnFreezePanes() - HasFreeze: {hasFreeze}");
                Console.WriteLine($"Freeze position - Row: {row}, Column: {column}, FrozenRows: {frozenRows}, FrozenColumns: {frozenColumns}");

                // Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}