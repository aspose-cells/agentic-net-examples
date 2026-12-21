// Title: Reset an Excel workbook's theme to the default using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells remove custom theme from an existing XLSX workbook | How to apply the default Excel theme programmatically with Aspose.Cells | Aspose.Cells set workbook theme to default colors in .NET | Reset workbook theme to default using the CustomTheme API in C#
// Tags: Aspose.Cells CustomTheme method | reset workbook theme .NET | apply default theme to XLSX | remove custom Excel theme C# | extract default theme colors Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;

// The example loads an existing workbook, creates a temporary workbook to obtain the standard theme colors for each ThemeColorType, builds a color array, and uses the CustomTheme method to assign a new theme named "DefaultTheme" with those colors, effectively clearing any custom theme before saving the file.
class Program
{
    static void Main(string[] args)
    {
        // Paths – adjust as needed
        string inputPath = "input.xlsx";
        string outputPath = "output.xlsx";

        try
        {
            // Load the existing workbook
            Workbook workbook = new Workbook(inputPath);

            // Create a temporary workbook that contains the default theme colors
            Workbook defaultThemeWorkbook = new Workbook();

            // Define the order of theme color types expected by CustomTheme (12 entries)
            ThemeColorType[] themeTypes = new ThemeColorType[]
            {
                ThemeColorType.Background1,
                ThemeColorType.Text1,
                ThemeColorType.Background2,
                ThemeColorType.Text2,
                ThemeColorType.Accent1,
                ThemeColorType.Accent2,
                ThemeColorType.Accent3,
                ThemeColorType.Accent4,
                ThemeColorType.Accent5,
                ThemeColorType.Accent6,
                ThemeColorType.Hyperlink,
                ThemeColorType.FollowedHyperlink
            };

            // Extract the default colors from the temporary workbook
            Color[] defaultColors = new Color[themeTypes.Length];
            for (int i = 0; i < themeTypes.Length; i++)
            {
                defaultColors[i] = defaultThemeWorkbook.GetThemeColor(themeTypes[i]);
            }

            // Apply a fresh theme using the default colors.
            // This effectively removes any custom theme that may have been present.
            workbook.CustomTheme("DefaultTheme", defaultColors);

            // Save the modified workbook
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook processed successfully. Saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
