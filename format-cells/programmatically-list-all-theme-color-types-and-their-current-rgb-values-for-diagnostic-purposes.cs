// Title: How to list all ThemeColorType values and their RGB values using Aspose.Cells for .NET
// Common Searches: C# code to get all theme colors from an Aspose.Cells workbook | How to enumerate ThemeColorType enum and obtain RGB values in Aspose.Cells | Retrieve default workbook theme color hex values with Aspose.Cells .NET | List workbook theme colors for debugging using Aspose.Cells
// Tags: Aspose.Cells GetThemeColor method | ThemeColorType enumeration iteration .NET | default workbook theme color extraction | diagnostic theme color listing C#

using System;
using System.Drawing;
using Aspose.Cells;

// The example creates a new Workbook, iterates through every ThemeColorType enum entry, uses Workbook.GetThemeColor to obtain the actual Color for each theme element, and prints the enum name together with its R, G, B components and hexadecimal value, handling any exceptions that may occur.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook (the default theme will be used)
            Workbook workbook = new Workbook();

            Console.WriteLine("Listing all ThemeColorType values and their current RGB colors:");
            Console.WriteLine("------------------------------------------------------------");

            // Iterate through every value defined in the ThemeColorType enum
            foreach (ThemeColorType type in Enum.GetValues(typeof(ThemeColorType)))
            {
                // Retrieve the actual Color for the current theme type
                Color themeColor = workbook.GetThemeColor(type);

                // Output the enum name and its RGB components
                Console.WriteLine($"{type,-20} => R:{themeColor.R,3} G:{themeColor.G,3} B:{themeColor.B,3}  (Hex: #{themeColor.R:X2}{themeColor.G:X2}{themeColor.B:X2})");
            }

            Console.WriteLine("------------------------------------------------------------");
            Console.WriteLine("Theme color listing completed successfully.");
        }
        catch (Exception ex)
        {
            // Any unexpected error should be reported, not hidden
            Console.Error.WriteLine($"Error occurred while listing theme colors: {ex.Message}");
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}
