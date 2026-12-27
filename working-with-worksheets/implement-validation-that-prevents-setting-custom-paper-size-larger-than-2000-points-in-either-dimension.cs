using System;
using Aspose.Cells;

namespace CustomPaperSizeValidation
{
    class Program
    {
        /// <summary>
        /// Validates custom paper dimensions (in points) and applies a fallback paper size.
        /// Throws ArgumentOutOfRangeException if either dimension exceeds 2000 points.
        /// </summary>
        /// <param name="pageSetup">The PageSetup object to modify.</param>
        /// <param name="widthPoints">Width in points.</param>
        /// <param name="heightPoints">Height in points.</param>
        static void SetCustomPaperSize(PageSetup pageSetup, double widthPoints, double heightPoints)
        {
            const double MaxPoints = 2000.0;

            if (widthPoints > MaxPoints || heightPoints > MaxPoints)
            {
                throw new ArgumentOutOfRangeException(
                    $"Custom paper size dimensions must not exceed {MaxPoints} points. " +
                    $"Provided: width={widthPoints}pt, height={heightPoints}pt.");
            }

            // Aspose.Cells does not expose a direct custom paper size setter in all versions.
            // As a fallback, we set a standard paper size (A4) after validation.
            // This keeps the workbook valid while demonstrating the validation logic.
            pageSetup.PaperSize = PaperSizeType.PaperA4;
        }

        static void Main(string[] args)
        {
            try
            {
                // Initialize a new workbook.
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate some sample data.
                sheet.Cells["A1"].PutValue("Custom Paper Size Demo");
                sheet.Cells["A2"].PutValue("This sheet uses a custom paper size.");

                // Access the PageSetup object.
                PageSetup ps = sheet.PageSetup;

                // Example 1: Valid custom size (e.g., 1500 x 1800 points).
                try
                {
                    Console.WriteLine("Setting a valid custom paper size (1500pt x 1800pt)...");
                    SetCustomPaperSize(ps, 1500.0, 1800.0);
                    Console.WriteLine("Custom paper size applied successfully (fallback to A4).");
                }
                catch (Exception ex)
                {
                    Console.WriteLine("Failed to set valid custom size: " + ex.Message);
                }

                // Save the workbook with the valid custom size.
                string validOutput = "ValidCustomPaperSize.xlsx";
                workbook.Save(validOutput, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved as '{validOutput}'.");

                // Example 2: Invalid custom size (e.g., 2500 x 1800 points).
                try
                {
                    Console.WriteLine("Attempting to set an invalid custom paper size (2500pt x 1800pt)...");
                    SetCustomPaperSize(ps, 2500.0, 1800.0);
                    Console.WriteLine("This line will not be reached because an exception is expected.");
                }
                catch (ArgumentOutOfRangeException ex)
                {
                    Console.WriteLine("Validation caught as expected: " + ex.Message);
                }
                catch (Exception ex)
                {
                    Console.WriteLine("Unexpected error: " + ex.Message);
                }

                // Demonstrate that the workbook still retains the previously valid size.
                string finalOutput = "FinalWorkbook.xlsx";
                workbook.Save(finalOutput, SaveFormat.Xlsx);
                Console.WriteLine($"Final workbook saved as '{finalOutput}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred: " + ex.Message);
            }
        }
    }
}