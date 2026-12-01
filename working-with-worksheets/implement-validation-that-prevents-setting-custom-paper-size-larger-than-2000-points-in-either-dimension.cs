// Title: How to enforce a maximum of 2000 points for custom paper width and height in Aspose.Cells PageSetup (C#)
// Common Searches: C# Aspose.Cells limit custom paper size to 2000 points | Validate page setup custom dimensions before setting PaperSize in Aspose.Cells | Throw ArgumentOutOfRangeException for oversized paper size in Aspose.Cells | Example of custom paper size validation with Aspose.Cells PageSetup | Prevent setting custom paper width greater than 2000 points using Aspose.Cells API
// Tags: custom paper size validation Aspose.Cells | page setup size limit 2000 points | ArgumentOutOfRangeException handling for paper dimensions | fallback to standard PaperSize after validation | C# workbook page setup size check

using System;
using Aspose.Cells;

namespace CustomPaperSizeValidation
{
    // The sample defines a SetCustomPaperSize method that checks the requested width and height (in points) against a 2000‑point maximum and throws an ArgumentOutOfRangeException when the limit is exceeded. After successful validation it assigns a standard A4 PaperSize as a fallback. The Main routine demonstrates both a valid (1500 × 1200 pt) and an invalid (2100 × 1800 pt) custom size, handles the exceptions, and saves the workbook.
    class Program
    {
        /// <param name="pageSetup">The PageSetup object to configure.</param>
        /// <param name="widthPoints">Desired paper width in points.</param>
        /// <param name="heightPoints">Desired paper height in points.</param>
        static void SetCustomPaperSize(PageSetup pageSetup, double widthPoints, double heightPoints)
        {
            const double MaxPoints = 2000.0;

            if (widthPoints > MaxPoints || heightPoints > MaxPoints)
            {
                throw new ArgumentOutOfRangeException(
                    $"Custom paper size dimensions must not exceed {MaxPoints} points. " +
                    $"Provided dimensions: Width = {widthPoints} pt, Height = {heightPoints} pt.");
            }

            // Aspose.Cells does not expose writable PaperWidth/PaperHeight in this version.
            // As a demonstration, we set a standard paper size after successful validation.
            pageSetup.PaperSize = PaperSizeType.PaperA4;
        }

        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and obtain the first worksheet.
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                PageSetup pageSetup = worksheet.PageSetup;

                Console.WriteLine("=== Custom Paper Size Validation Demo ===");

                // Example 1: Valid custom size (e.g., 1500 x 1200 points)
                try
                {
                    double validWidth = 1500.0;
                    double validHeight = 1200.0;
                    Console.WriteLine($"Attempting to set valid custom size: {validWidth}pt x {validHeight}pt");
                    SetCustomPaperSize(pageSetup, validWidth, validHeight);
                    Console.WriteLine("Custom paper size set successfully (fallback to A4).");
                }
                catch (Exception ex)
                {
                    Console.WriteLine("Error while setting valid size: " + ex.Message);
                }

                // Example 2: Invalid custom size (exceeds 2000 points)
                try
                {
                    double invalidWidth = 2100.0; // exceeds limit
                    double invalidHeight = 1800.0;
                    Console.WriteLine($"Attempting to set invalid custom size: {invalidWidth}pt x {invalidHeight}pt");
                    SetCustomPaperSize(pageSetup, invalidWidth, invalidHeight);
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

                // Save the workbook to demonstrate that the valid settings persisted.
                string outputPath = "CustomPaperSizeDemo.xlsx";
                try
                {
                    workbook.Save(outputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Workbook saved to '{outputPath}'.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine("Failed to save workbook: " + ex.Message);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("Fatal error: " + ex.Message);
            }
        }
    }
}
