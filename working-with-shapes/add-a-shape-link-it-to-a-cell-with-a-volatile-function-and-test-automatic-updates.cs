// Title: Link a picture shape to a volatile NOW() cell and auto‑refresh it with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# link picture shape to a cell containing a volatile function | How to automatically refresh a linked picture after recalculating NOW() in Aspose.Cells | Insert an in‑memory PNG and bind it to a worksheet cell using Aspose.Cells .NET | Set picture placement to MoveAndSize when linking to a cell formula in Aspose.Cells | Use Workbook.CalculateFormula to trigger linked shape updates in C# Aspose.Cells
// Tags: picture shape cell formula binding Aspose.Cells | volatile NOW function shape refresh | base64 PNG picture insertion Aspose.Cells | PlacementType.MoveAndSize picture Aspose.Cells | recalculate workbook update linked objects

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeLinkedToVolatileFunction
{
    // The example creates a workbook, writes the volatile NOW() formula to cell A1, inserts a tiny PNG from a Base64 string, links the picture to A1 via a formula, sets its placement to MoveAndSize, pauses, recalculates the workbook to generate a new timestamp, and saves the file, demonstrating that the linked picture updates automatically.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // ------------------------------------------------------------
                // 1. Put a volatile function (NOW) into cell A1
                // ------------------------------------------------------------
                cells["A1"].Formula = "=NOW()";

                // Calculate the formula to obtain the initial value
                workbook.CalculateFormula();
                Console.WriteLine("Initial NOW() value in A1: " + cells["A1"].StringValue);

                // ------------------------------------------------------------
                // 2. Prepare an in‑memory picture (a tiny PNG)
                // ------------------------------------------------------------
                // Base64 encoded 1x1 pixel PNG (transparent)
                const string pngBase64 = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+XK2cAAAAASUVORK5CYII=";
                byte[] pngBytes = Convert.FromBase64String(pngBase64);

                using (MemoryStream pictureStream = new MemoryStream(pngBytes))
                {
                    // ------------------------------------------------------------
                    // 3. Add the picture to the worksheet
                    // ------------------------------------------------------------
                    // AddPicture returns the index of the inserted picture
                    int pictureIndex = worksheet.Pictures.Add(2, 1, pictureStream);
                    Picture picture = worksheet.Pictures[pictureIndex];

                    // ------------------------------------------------------------
                    // 4. Link the picture to cell A1 using a formula
                    // ------------------------------------------------------------
                    picture.Formula = "=$A$1";
                    picture.Placement = PlacementType.MoveAndSize;

                    // ------------------------------------------------------------
                    // 5. Demonstrate automatic update of the linked picture
                    // ------------------------------------------------------------
                    // Wait a couple of seconds so that NOW() will return a different value
                    System.Threading.Thread.Sleep(2000);

                    // Re‑calculate the workbook; the volatile function will produce a new timestamp
                    workbook.CalculateFormula();

                    // Output the updated value of A1
                    Console.WriteLine("Updated NOW() value in A1 after recalculation: " + cells["A1"].StringValue);

                    // Save the workbook to verify the linked picture visually (if opened in Excel)
                    string outputPath = "ShapeLinkedToVolatileFunction.xlsx";
                    workbook.Save(outputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Workbook saved to '{outputPath}'. Open it in Excel to see the linked picture update.");
                }

                // Dispose of the workbook (optional)
                workbook.Dispose();
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}
