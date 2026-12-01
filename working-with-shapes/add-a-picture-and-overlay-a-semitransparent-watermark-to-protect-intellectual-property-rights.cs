// Title: Add a PNG logo and a semi‑transparent diagonal CONFIDENTIAL watermark to an Excel worksheet using Aspose.Cells for .NET
// Common Searches: how to insert a PNG logo into the first worksheet with Aspose.Cells C# | Aspose.Cells C# create a diagonal semi transparent text watermark on an Excel sheet | set rotation and transparency for a shape watermark using Aspose.Cells .NET | add a free‑floating shape watermark to protect an Excel workbook with Aspose.Cells | save workbook with picture and watermark as .xlsx using Aspose.Cells API
// Tags: insert picture worksheet Aspose.Cells C# | create diagonal text watermark Aspose.Cells | shape transparency Aspose.Cells .NET | rotate watermark shape Excel Aspose.Cells | free floating shape placement Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace AsposeCellsWatermarkDemo
{
    // The example loads (or creates) a workbook, inserts a PNG logo at the top‑left cell, adds a text effect shape with the word "CONFIDENTIAL", rotates it -45°, sets its fill transparency to 50% and hides the outline, locks the shape, and saves the result as an XLSX file using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust these as needed or pass via command‑line arguments.
            string inputExcelPath = "input.xlsx";
            string picturePath = "logo.png";
            string outputExcelPath = "output.xlsx";

            try
            {
                // ------------------------------------------------------------
                // 1. Load or create the workbook.
                // ------------------------------------------------------------
                Workbook workbook;
                if (File.Exists(inputExcelPath))
                {
                    workbook = new Workbook(inputExcelPath);
                    Console.WriteLine($"Loaded workbook from \"{inputExcelPath}\".");
                }
                else
                {
                    workbook = new Workbook();
                    Console.WriteLine($"Input file not found. Created a new workbook.");
                }

                // ------------------------------------------------------------
                // 2. Get the first worksheet (or create one if none exists).
                // ------------------------------------------------------------
                Worksheet sheet = workbook.Worksheets[0];
                if (sheet == null)
                {
                    sheet = workbook.Worksheets[workbook.Worksheets.Add()];
                }

                // ------------------------------------------------------------
                // 3. Insert a picture (e.g., a logo) at the top‑left corner.
                // ------------------------------------------------------------
                try
                {
                    if (!File.Exists(picturePath))
                    {
                        Console.WriteLine($"Picture file \"{picturePath}\" not found. Skipping picture insertion.");
                    }
                    else
                    {
                        using (FileStream picStream = new FileStream(picturePath, FileMode.Open, FileAccess.Read))
                        {
                            int pictureIndex = sheet.Pictures.Add(0, 0, picStream);
                            Picture picture = sheet.Pictures[pictureIndex];
                            picture.Name = "CompanyLogo";

                            Console.WriteLine($"Inserted picture \"{picturePath}\" as \"{picture.Name}\".");
                        }
                    }
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine("Error inserting picture:");
                    Console.Error.WriteLine(ex.Message);
                }

                // ------------------------------------------------------------
                // 4. Add a semi‑transparent text watermark.
                // ------------------------------------------------------------
                try
                {
                    // AddTextEffect requires 12 parameters (including height, width, and offsets).
                    Shape watermark = sheet.Shapes.AddTextEffect(
                        MsoPresetTextEffect.TextEffect1, // preset effect
                        "CONFIDENTIAL",                 // watermark text
                        "Arial",                        // font name
                        72,                             // font size
                        false,                          // bold
                        false,                          // italic
                        5,                              // start row (zero‑based)
                        5,                              // start column (zero‑based)
                        0,                              // height (ignored for text)
                        0,                              // width  (ignored for text)
                        0,                              // upper‑left row offset
                        0);                             // upper‑left column offset

                    // Approximate placement: row height ≈ 15 points, column width ≈ 64 points.
                    watermark.Top = 15 * 10;   // approx. row 10
                    watermark.Left = 64 * 5;   // approx. column 5

                    // Rotate the watermark for a classic diagonal look.
                    watermark.RotationAngle = -45;

                    // Make the text semi‑transparent.
                    watermark.Fill.Transparency = 0.5;   // 0 = opaque, 1 = fully transparent
                    watermark.Line.Transparency = 1.0;  // hide the outline

                    // Ensure the watermark does not interfere with cell editing.
                    watermark.IsLocked = true;
                    watermark.Placement = PlacementType.FreeFloating;

                    Console.WriteLine("Added semi‑transparent watermark.");
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine("Error adding watermark:");
                    Console.Error.WriteLine(ex.Message);
                }

                // ------------------------------------------------------------
                // 5. Save the workbook.
                // ------------------------------------------------------------
                workbook.Save(outputExcelPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputExcelPath}\".");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
