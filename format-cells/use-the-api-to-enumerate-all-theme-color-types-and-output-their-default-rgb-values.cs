// Title: C# example to list all Aspose.Cells ThemeColorType values with their default RGB and hex codes
// Common Searches: how to get default theme colors from Aspose.Cells workbook in C# | list ThemeColorType enum values and RGB values using Aspose.Cells API | retrieve hex code for each theme color in Aspose.Cells C# | enumerate default theme palette colors with Aspose.Cells GetThemeColor method | C# code to display Aspose.Cells theme colors and their RGB components
// Tags: Aspose.Cells GetThemeColor usage | enumerate ThemeColorType enum | default theme palette RGB values | C# workbook theme color extraction | display theme colors hex representation

using System;
using System.Drawing;
using Aspose.Cells;

namespace ThemeColorEnumerator
{
    // The sample creates a Workbook, iterates through every ThemeColorType enum member, calls workbook.GetThemeColor to obtain the default Color, and prints each theme type with its R, G, B components and hexadecimal code to the console.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Initialize a new workbook (no file needed for theme access)
                using (Workbook workbook = new Workbook())
                {
                    Console.WriteLine("Default Theme Colors (RGB values):");
                    Console.WriteLine("-----------------------------------");

                    // Enumerate all values of the ThemeColorType enum
                    foreach (ThemeColorType themeType in Enum.GetValues(typeof(ThemeColorType)))
                    {
                        // Retrieve the default color for the current theme type
                        Color color = workbook.GetThemeColor(themeType);

                        // Output the theme type and its RGB components
                        Console.WriteLine($"{themeType}: R={color.R}, G={color.G}, B={color.B} (Hex: #{color.R:X2}{color.G:X2}{color.B:X2})");
                    }
                }
            }
            catch (Exception ex)
            {
                // Any unexpected error will be reported to the console
                Console.WriteLine("An error occurred while enumerating theme colors:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
