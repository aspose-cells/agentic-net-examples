using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace AsposeCellsShadowDemo
{
    // Extension methods for Worksheet to add pictures with a predefined shadow style
    public static class WorksheetExtensions
    {
        /// <summary>
        /// Adds a picture to the worksheet and automatically applies a predefined shadow effect.
        /// </summary>
        /// <param name="worksheet">Target worksheet.</param>
        /// <param name="picturePath">Full path to the picture file.</param>
        /// <param name="upperLeftRow">Zero‑based row index of the upper‑left corner.</param>
        /// <param name="upperLeftColumn">Zero‑based column index of the upper‑left corner.</param>
        /// <param name="upperLeftRowOffset">Offset in points from the upper‑left row.</param>
        /// <param name="upperLeftColumnOffset">Offset in points from the upper‑left column.</param>
        /// <returns>The created Picture object.</returns>
        public static Picture AddPictureWithShadow(this Worksheet worksheet,
                                                   string picturePath,
                                                   int upperLeftRow,
                                                   int upperLeftColumn,
                                                   int upperLeftRowOffset,
                                                   int upperLeftColumnOffset)
        {
            if (worksheet == null) throw new ArgumentNullException(nameof(worksheet));
            if (string.IsNullOrWhiteSpace(picturePath)) throw new ArgumentException("Picture path must be provided.", nameof(picturePath));
            if (!File.Exists(picturePath)) throw new FileNotFoundException("Picture file not found.", picturePath);

            // Add the picture; the Add method returns the picture index.
            int pictureIndex = worksheet.Pictures.Add(upperLeftRow, upperLeftColumn, upperLeftRowOffset, upperLeftColumnOffset, picturePath);
            Picture picture = worksheet.Pictures[pictureIndex];

            // Apply the predefined shadow style.
            ApplyPredefinedShadow(picture);

            return picture;
        }

        /// <summary>
        /// Configures a picture's ShadowEffect with a predefined style.
        /// </summary>
        /// <param name="picture">The picture shape to style.</param>
        private static void ApplyPredefinedShadow(Picture picture)
        {
            if (picture == null) throw new ArgumentNullException(nameof(picture));

            // Access the ShadowEffect object.
            ShadowEffect shadow = picture.ShadowEffect;

            // Predefined style: offset diagonal bottom‑right, semi‑transparent dark gray.
            shadow.PresetType = PresetShadowType.OffsetDiagonalBottomRight;

            // Create a semi‑transparent dark gray color.
            Workbook wb = picture.Worksheet.Workbook;
            CellsColor shadowColor = wb.CreateCellsColor();
            // ARGB: 128 (alpha) << 24 | 64 (red) << 16 | 64 (green) << 8 | 64 (blue)
            shadowColor.Argb = (128 << 24) | (64 << 16) | (64 << 8) | 64;
            shadow.Color = shadowColor;

            // Additional shadow properties.
            shadow.Transparency = 0.4; // 40% transparent
            shadow.Blur = 10;          // Blur radius in points
            shadow.Distance = 15;      // Distance from the shape in points
            shadow.Angle = 45;         // Angle in degrees
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            // Adjust these paths as needed.
            string outputPath = "WorkbookWithShadowedPictures.xlsx";
            string picturePath = "sample_image.png"; // Ensure this file exists in the executable directory.

            try
            {
                // Verify that the picture file exists before proceeding.
                if (!File.Exists(picturePath))
                {
                    Console.Error.WriteLine($"Picture file not found: {Path.GetFullPath(picturePath)}");
                    return;
                }

                // Create a new workbook.
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Images";

                // Demonstrate adding multiple pictures using the extension method.
                // Parameters: row, column, rowOffset (points), columnOffset (points)
                sheet.AddPictureWithShadow(picturePath, 2, 1, 0, 0);
                sheet.AddPictureWithShadow(picturePath, 10, 3, 5, 5);
                sheet.AddPictureWithShadow(picturePath, 18, 5, 10, 10);

                // Save the workbook.
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to '{Path.GetFullPath(outputPath)}'.");
            }
            catch (Exception ex)
            {
                // Output full details of any error.
                Console.Error.WriteLine("An error occurred while creating the workbook:");
                Console.Error.WriteLine(ex.ToString());
            }
        }
    }
}