using System;
using System.Diagnostics;
using Aspose.Cells;

namespace FreezePanesTimingDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Initialize a new workbook
                Workbook workbook = new Workbook();

                // Access the default worksheet
                Worksheet sheet1 = workbook.Worksheets[0];
                sheet1.Name = "FirstSheet";

                // Populate some sample data
                sheet1.Cells["A1"].PutValue("Item");
                sheet1.Cells["B1"].PutValue("Quantity");
                for (int i = 2; i <= 20; i++)
                {
                    sheet1.Cells[$"A{i}"].PutValue($"Product {i - 1}");
                    sheet1.Cells[$"B{i}"].PutValue(i * 10);
                }

                // First FreezePanes call using integer parameters
                MeasureFreezePanes(
                    worksheet: sheet1,
                    description: "FirstSheet - integer parameters",
                    freezeAction: () => sheet1.FreezePanes(5, 3, 4, 2));

                // Add a second worksheet and perform a FreezePanes call using cell name
                int sheet2Index = workbook.Worksheets.Add();
                Worksheet sheet2 = workbook.Worksheets[sheet2Index];
                sheet2.Name = "SecondSheet";

                // Populate some data in the second sheet
                sheet2.Cells["A1"].PutValue("Date");
                sheet2.Cells["B1"].PutValue("Sales");
                DateTime startDate = new DateTime(2023, 1, 1);
                for (int i = 2; i <= 15; i++)
                {
                    sheet2.Cells[$"A{i}"].PutValue(startDate.AddDays(i - 2));
                    sheet2.Cells[$"B{i}"].PutValue(i * 100);
                }

                // Second FreezePanes call using cell name
                MeasureFreezePanes(
                    worksheet: sheet2,
                    description: "SecondSheet - cell name parameters",
                    freezeAction: () => sheet2.FreezePanes("C4", 3, 3));

                // Save the workbook to verify that the freeze panes are applied
                string outputPath = "FreezePanesTimingResult.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"An error occurred: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Executes a FreezePanes operation on the supplied worksheet while measuring its execution time.
        /// </summary>
        /// <param name="worksheet">The worksheet on which to apply FreezePanes.</param>
        /// <param name="description">A textual description used in logging.</param>
        /// <param name="freezeAction">An Action that performs the actual FreezePanes call.</param>
        private static void MeasureFreezePanes(Worksheet worksheet, string description, Action freezeAction)
        {
            if (worksheet == null) throw new ArgumentNullException(nameof(worksheet));
            if (freezeAction == null) throw new ArgumentNullException(nameof(freezeAction));

            Stopwatch sw = new Stopwatch();
            sw.Start();

            try
            {
                freezeAction();
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"FreezePanes failed for '{description}': {ex.Message}");
                throw; // rethrow to allow outer handler to capture
            }
            finally
            {
                sw.Stop();
            }

            Console.WriteLine($"{description}: FreezePanes completed in {sw.Elapsed.TotalMilliseconds} ms.");
        }
    }
}