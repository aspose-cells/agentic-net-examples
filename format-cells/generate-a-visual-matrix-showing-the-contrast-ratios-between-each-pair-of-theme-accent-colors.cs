// Title: Generate a contrast‑ratio matrix of workbook theme accent colors in an Excel file using Aspose.Cells for .NET (C#)
// Common Searches: aspocells c# calculate contrast ratio for each pair of workbook theme accent colors | how to create a color contrast matrix in Excel with Aspose.Cells .NET | C# example to retrieve theme accent colors and export contrast table to .xlsx | write a contrast‑ratio table of theme accents using Aspose.Cells API | format cells with two decimal places in Aspose.Cells when generating contrast matrix
// Tags: compute color contrast ratio Aspose.Cells | retrieve workbook theme accent colors C# | write contrast matrix to .xlsx using Aspose.Cells | apply two‑decimal number format Aspose.Cells | generate theme accent contrast table .NET | use ThemeColorType enumeration Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;

namespace ContrastMatrixGenerator
{
    // The C# program creates a new workbook, extracts the six theme accent colors via Workbook.GetThemeColor, calculates the contrast ratio for every color pair using relative luminance, populates a matrix with rounded ratios and header labels, applies a two‑decimal number format and basic styling, and saves the result as ContrastMatrix.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Define the theme accent types we are interested in
                ThemeColorType[] accentTypes = new ThemeColorType[]
                {
                    ThemeColorType.Accent1,
                    ThemeColorType.Accent2,
                    ThemeColorType.Accent3,
                    ThemeColorType.Accent4,
                    ThemeColorType.Accent5,
                    ThemeColorType.Accent6
                };

                // Retrieve the actual colors for each accent type
                Color[] accentColors = new Color[accentTypes.Length];
                for (int i = 0; i < accentTypes.Length; i++)
                {
                    accentColors[i] = workbook.GetThemeColor(accentTypes[i]);
                }

                // Write header labels (top row)
                cells[0, 0].PutValue(string.Empty); // top‑left corner empty
                for (int col = 0; col < accentTypes.Length; col++)
                {
                    cells[0, col + 1].PutValue(accentTypes[col].ToString());
                }

                // Write header labels (first column) and compute contrast ratios
                for (int row = 0; row < accentTypes.Length; row++)
                {
                    // Row header
                    cells[row + 1, 0].PutValue(accentTypes[row].ToString());

                    for (int col = 0; col < accentTypes.Length; col++)
                    {
                        double ratio = ComputeContrastRatio(accentColors[row], accentColors[col]);
                        double rounded = Math.Round(ratio, 2);
                        cells[row + 1, col + 1].PutValue(rounded);

                        // Apply number format (two decimal places) to the cell
                        Style style = workbook.CreateStyle();
                        style.Number = 2;
                        cells[row + 1, col + 1].SetStyle(style);
                    }
                }

                // Optional: add a simple table style for better visual appearance
                Style tableStyle = workbook.CreateStyle();
                tableStyle.Font.Size = 11;
                tableStyle.Font.Name = "Calibri";

                // Apply the style to the whole sheet (font and number format)
                StyleFlag flag = new StyleFlag();
                flag.Font = true;
                flag.NumberFormat = true; // use NumberFormat instead of Number for compatibility
                sheet.Cells.ApplyStyle(tableStyle, flag);

                // Save the workbook
                string outputPath = "ContrastMatrix.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Contrast matrix saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while generating the contrast matrix:");
                Console.WriteLine(ex.Message);
            }
        }

        /// <param name="c1">First color.</param>
        /// <param name="c2">Second color.</param>
        /// <returns>Contrast ratio (>=1, typically up to 21).</returns>
        private static double ComputeContrastRatio(Color c1, Color c2)
        {
            double l1 = GetRelativeLuminance(c1);
            double l2 = GetRelativeLuminance(c2);

            // Ensure l1 is the lighter luminance
            if (l2 > l1)
            {
                double temp = l1;
                l1 = l2;
                l2 = temp;
            }

            return (l1 + 0.05) / (l2 + 0.05);
        }

        /// <param name="color">The color.</param>
        /// <returns>Relative luminance (0..1).</returns>
        private static double GetRelativeLuminance(Color color)
        {
            double RsRGB = color.R / 255.0;
            double GsRGB = color.G / 255.0;
            double BsRGB = color.B / 255.0;

            double R = (RsRGB <= 0.03928) ? RsRGB / 12.92 : Math.Pow((RsRGB + 0.055) / 1.055, 2.4);
            double G = (GsRGB <= 0.03928) ? GsRGB / 12.92 : Math.Pow((GsRGB + 0.055) / 1.055, 2.4);
            double B = (BsRGB <= 0.03928) ? BsRGB / 12.92 : Math.Pow((BsRGB + 0.055) / 1.055, 2.4);

            return 0.2126 * R + 0.7152 * G + 0.0722 * B;
        }
    }
}
