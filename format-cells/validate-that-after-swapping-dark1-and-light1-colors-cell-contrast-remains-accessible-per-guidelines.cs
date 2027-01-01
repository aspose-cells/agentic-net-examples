// Title: C# example: Verify WCAG 2.1 contrast after swapping Dark1 and Light1 theme colors in an Excel cell with Aspose.Cells
// Common Searches: how to validate WCAG contrast ratio after swapping Dark1 and Light1 in an Excel workbook using Aspose.Cells C# | c# Aspose.Cells example for computing text readability after theme color swap | Aspose.Cells calculate contrast ratio between foreground and background colors in a cell | verify accessibility compliance of Excel cell style after swapping theme colors with Aspose.Cells | C# code to check if swapped Dark1 Light1 colors meet WCAG AA contrast requirement in Excel
// Tags: swap theme colors Aspose.Cells | calculate WCAG contrast Aspose.Cells | Excel cell style accessibility validation | foreground background color contrast Aspose.Cells | theme color swapping workbook Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;

namespace ThemeColorSwapValidation
{
    // The sample creates an Excel workbook, applies a style with simulated Dark1 (black) foreground and Light1 (white) background to cell A1, swaps these theme colors, recalculates the effective foreground and background colors, computes the WCAG contrast ratio using the standard luminance formula, checks that the ratio meets the 4.5:1 AA threshold, and saves the workbook before and after the swap.
    class Program
    {
        private static double GetLuminance(Color color)
        {
            // Convert sRGB components to the range 0..1
            double RsRGB = color.R / 255.0;
            double GsRGB = color.G / 255.0;
            double BsRGB = color.B / 255.0;

            // Apply the gamma correction
            double R = RsRGB <= 0.03928 ? RsRGB / 12.92 : Math.Pow((RsRGB + 0.055) / 1.055, 2.4);
            double G = GsRGB <= 0.03928 ? GsRGB / 12.92 : Math.Pow((GsRGB + 0.055) / 1.055, 2.4);
            double B = BsRGB <= 0.03928 ? BsRGB / 12.92 : Math.Pow((BsRGB + 0.055) / 1.055, 2.4);

            // Relative luminance formula (Rec. ITU-R BT.709)
            return 0.2126 * R + 0.7152 * G + 0.0722 * B;
        }

        private static double GetContrastRatio(Color fore, Color back)
        {
            double L1 = GetLuminance(fore);
            double L2 = GetLuminance(back);
            // Ensure L1 is the lighter color
            if (L2 > L1)
            {
                double tmp = L1;
                L1 = L2;
                L2 = tmp;
            }
            return (L1 + 0.05) / (L2 + 0.05);
        }

        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // 2. Create a style with explicit foreground (Dark1) and background (Light1) colors
                Style style = workbook.CreateStyle();
                style.Pattern = BackgroundType.Solid;
                style.ForegroundColor = Color.Black; // Simulate Dark1
                style.BackgroundColor = Color.White; // Simulate Light1

                // Apply the style to cell A1 and put some text
                Cell cell = cells["A1"];
                cell.PutValue("Theme Test");
                cell.SetStyle(style);

                // Save the workbook before swapping (optional, for visual inspection)
                workbook.Save("BeforeSwap.xlsx");

                // 3. Capture original colors
                Color originalForeground = style.ForegroundColor;
                Color originalBackground = style.BackgroundColor;

                Console.WriteLine($"Original Foreground (simulated Dark1): {originalForeground}");
                Console.WriteLine($"Original Background (simulated Light1): {originalBackground}");

                // 4. Swap the foreground and background colors
                style.ForegroundColor = originalBackground;
                style.BackgroundColor = originalForeground;
                cell.SetStyle(style); // Reapply the modified style

                // 5. Retrieve the effective colors after the swap
                Style appliedStyle = cell.GetStyle();
                Color effectiveForeground = appliedStyle.ForegroundColor;
                Color effectiveBackground = appliedStyle.BackgroundColor;

                Console.WriteLine($"Effective Foreground after swap: {effectiveForeground}");
                Console.WriteLine($"Effective Background after swap: {effectiveBackground}");

                // 6. Validate contrast ratio (WCAG AA requires >= 4.5 for normal text)
                double contrast = GetContrastRatio(effectiveForeground, effectiveBackground);
                Console.WriteLine($"Contrast Ratio: {contrast:F2}:1");

                const double MinimumContrast = 4.5;
                if (contrast >= MinimumContrast)
                {
                    Console.WriteLine("PASS: Contrast meets accessibility guidelines.");
                }
                else
                {
                    Console.WriteLine("FAIL: Contrast does NOT meet accessibility guidelines.");
                }

                // 7. Save the workbook after swapping
                workbook.Save("AfterSwap.xlsx");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
