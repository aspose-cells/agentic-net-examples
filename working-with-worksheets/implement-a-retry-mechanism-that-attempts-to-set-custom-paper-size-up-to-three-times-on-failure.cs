using System;
using Aspose.Cells;

namespace SetCustomPaperSizeWithRetry
{
    class Program
    {
        /// <summary>
        /// Attempts to set the workbook's default paper size up to a specified number of times.
        /// </summary>
        /// <param name="workbook">The workbook whose settings will be modified.</param>
        /// <param name="paperSize">The desired PaperSizeType value.</param>
        /// <param name="maxAttempts">Maximum number of attempts (including the first try).</param>
        static void SetPaperSizeWithRetry(Workbook workbook, PaperSizeType paperSize, int maxAttempts = 3)
        {
            if (workbook == null) throw new ArgumentNullException(nameof(workbook));
            if (maxAttempts < 1) throw new ArgumentOutOfRangeException(nameof(maxAttempts), "maxAttempts must be at least 1.");

            int attempt = 0;
            while (true)
            {
                attempt++;
                try
                {
                    // Attempt to set the paper size.
                    workbook.Settings.PaperSize = paperSize;

                    // Verify that the setting was applied.
                    // For worksheets, the PageSetup inherits the workbook default unless overridden.
                    Console.WriteLine($"Attempt {attempt}: Paper size set to {workbook.Settings.PaperSize} successfully.");
                    break; // Success, exit loop.
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Attempt {attempt}: Failed to set paper size. Exception: {ex.Message}");

                    if (attempt >= maxAttempts)
                    {
                        Console.WriteLine("Maximum retry attempts reached. Giving up.");
                        // Rethrow or handle as needed. Here we rethrow to let the caller know.
                        throw;
                    }

                    // Optional: small delay before retrying.
                    System.Threading.Thread.Sleep(200);
                }
            }
        }

        static void Main(string[] args)
        {
            // Path to output file (adjust as needed).
            const string outputPath = "CustomPaperSizeDemo.xlsx";

            try
            {
                // Create a new workbook (empty workbook with a default worksheet).
                Workbook workbook = new Workbook();

                // Desired custom paper size.
                PaperSizeType desiredPaperSize = PaperSizeType.PaperA5;

                // Apply the paper size with retry logic.
                SetPaperSizeWithRetry(workbook, desiredPaperSize, maxAttempts: 3);

                // Optionally, demonstrate that the worksheet inherits the setting.
                Worksheet ws = workbook.Worksheets[0];
                Console.WriteLine($"Worksheet 0 PageSetup PaperSize: {ws.PageSetup.PaperSize}");

                // Save the workbook to verify that the setting persists.
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Any unhandled exception will be reported here.
                Console.WriteLine($"Unhandled exception: {ex.GetType().Name} - {ex.Message}");
            }
        }
    }
}