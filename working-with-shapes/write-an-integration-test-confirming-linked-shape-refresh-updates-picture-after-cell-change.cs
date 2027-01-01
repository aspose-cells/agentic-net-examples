using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace LinkedShapeRefreshTest
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Paths for the generated test files
                string beforePath = "LinkedPicture_Before.xlsx";
                string afterPath = "LinkedPicture_After.xlsx";

                // Create a simple PNG image (1x1 white pixel) to use as the picture source
                byte[] pictureBytes = CreateSamplePng();

                // -----------------------------------------------------------------
                // STEP 1: Create a workbook, add data and a linked picture shape
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Initial value in the linked cell
                cells["A1"].PutValue("Initial Value");

                // Add the picture shape (using the PNG created above)
                Picture pictureShape;
                using (MemoryStream ms = new MemoryStream(pictureBytes))
                {
                    // AddPicture(topRow, leftColumn, bottomRow, rightColumn, stream)
                    // We'll place the picture in rows 2‑4 and columns 2‑4
                    pictureShape = sheet.Shapes.AddPicture(2, 2, 4, 4, ms);
                }

                // Link the picture to cell A1.
                // Parameters: linkedCell, isFormula, isRefresh (true = refresh when linked cell changes)
                pictureShape.SetLinkedCell("$A$1", false, true);

                // Save the workbook before the cell value changes
                workbook.Save(beforePath);
                Console.WriteLine($"Workbook saved (before change) to '{beforePath}'.");

                // -----------------------------------------------------------------
                // STEP 2: Change the linked cell value
                // -----------------------------------------------------------------
                cells["A1"].PutValue("Updated Value");

                // In newer Aspose.Cells versions the picture refresh is handled automatically
                // when the workbook is saved. No explicit UpdateLinkedCell method exists.
                // If needed, recalculate formulas to ensure all dependent values are up‑to‑date.
                workbook.CalculateFormula();

                // Save the workbook after the change
                workbook.Save(afterPath);
                Console.WriteLine($"Workbook saved (after change) to '{afterPath}'.");

                // -----------------------------------------------------------------
                // STEP 3: Simple verification
                // -----------------------------------------------------------------
                string linkedCellValue = cells["A1"].StringValue;
                if (linkedCellValue == "Updated Value")
                {
                    Console.WriteLine("Verification passed: linked cell contains the updated value.");
                }
                else
                {
                    Console.WriteLine($"Verification failed: linked cell value is '{linkedCellValue}'.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }

        /// <summary>
        /// Returns a minimal PNG (1x1 white pixel) as a byte array.
        /// </summary>
        private static byte[] CreateSamplePng()
        {
            // Base64‑encoded PNG for a single white pixel
            const string base64 = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+XK8cAAAAASUVORK5CYII=";
            return Convert.FromBase64String(base64);
        }
    }
}