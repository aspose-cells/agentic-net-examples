using System;
using System.IO;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Drawing;

class Program
{
    static void Main()
    {
        // Path where the resulting Excel file will be saved
        string outputPath = Path.Combine(Environment.CurrentDirectory, "PictureFrontDemo.xlsx");
        // Ensure the output directory exists
        Directory.CreateDirectory(Path.GetDirectoryName(outputPath));

        // Temporary image file used for the picture shape
        string tempImagePath = Path.Combine(Path.GetTempPath(), "AsposeTempImage.png");

        try
        {
            // ------------------------------------------------------------
            // 1. Create a simple PNG image (1x1 transparent pixel) and save it.
            // ------------------------------------------------------------
            const string base64Png = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+XK6cAAAAASUVORK5CYII=";
            byte[] pngBytes = Convert.FromBase64String(base64Png);
            File.WriteAllBytes(tempImagePath, pngBytes);

            // ------------------------------------------------------------
            // 2. Create a new workbook and get the first worksheet.
            // ------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // ------------------------------------------------------------
            // 3. Add a background rectangle shape (will be covered later).
            // ------------------------------------------------------------
            Shape backgroundRect = sheet.Shapes.AddRectangle(2, 0, 2, 0, 150, 300);
            backgroundRect.Fill.FillType = FillType.Solid;
            backgroundRect.Fill.SolidFill.Color = Color.LightBlue;
            backgroundRect.Line.Weight = 2;
            backgroundRect.Line.DashStyle = MsoLineDashStyle.Solid;

            // ------------------------------------------------------------
            // 4. Add a picture shape using the temporary image file.
            // ------------------------------------------------------------
            Shape pictureShape;
            if (File.Exists(tempImagePath))
            {
                using (FileStream fs = new FileStream(tempImagePath, FileMode.Open, FileAccess.Read))
                {
                    pictureShape = sheet.Shapes.AddPicture(3, 3, fs, 120, 120);
                }
            }
            else
            {
                throw new FileNotFoundException("Temporary image file not found.", tempImagePath);
            }

            // ------------------------------------------------------------
            // 5. Add another shape (an oval) that will initially appear on top.
            // ------------------------------------------------------------
            Oval overlayOval = sheet.Shapes.AddOval(4, 0, 4, 0, 100, 100);
            overlayOval.Fill.FillType = FillType.Solid;
            overlayOval.Fill.SolidFill.Color = Color.FromArgb(128, Color.Red); // semi‑transparent red
            overlayOval.Line.Weight = 1;
            overlayOval.Line.DashStyle = MsoLineDashStyle.Solid;

            // ------------------------------------------------------------
            // 6. Bring the picture shape to the front of the drawing order.
            // ------------------------------------------------------------
            pictureShape.ToFrontOrBack(10); // positive value moves shape forward

            // ------------------------------------------------------------
            // 7. Save the workbook.
            // ------------------------------------------------------------
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to: {outputPath}");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("An error occurred while creating the workbook:");
            Console.Error.WriteLine(ex.Message);
            Console.Error.WriteLine(ex.StackTrace);
        }
        finally
        {
            // Clean up the temporary image file if it exists.
            if (File.Exists(tempImagePath))
            {
                try { File.Delete(tempImagePath); } catch { /* ignore cleanup errors */ }
            }
        }
    }
}