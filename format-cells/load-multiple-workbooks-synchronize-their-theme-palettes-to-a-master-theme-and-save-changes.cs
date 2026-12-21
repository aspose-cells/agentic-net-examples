// Title: Copy a master Excel theme to multiple workbooks and overwrite them with Aspose.Cells for .NET (C#)
// Common Searches: C# code to copy an Excel theme from a master workbook to several other workbooks using Aspose.Cells | How to batch update Excel theme palettes across multiple files with Aspose.Cells .NET | Aspose.Cells CopyTheme example for synchronizing theme colors in many workbooks | Verify theme accent colors after copying a theme in Aspose.Cells C# | Overwrite existing Excel files after applying a master theme with Aspose.Cells
// Tags: Aspose.Cells CopyTheme API usage | Excel theme synchronization batch processing | C# update workbook theme palette | check theme accent colors Aspose.Cells | save workbook after theme modification Aspose.Cells

using System;
using System.Collections.Generic;
using System.IO;
using System.Drawing;               // Needed for Color
using Aspose.Cells;

namespace ThemeSynchronizer
{
    // The sample loads a master workbook, reads its theme, then iterates over each target workbook, copies the master theme using Workbook.CopyTheme, optionally validates an accent color with GetThemeColor, and saves the workbook back, overwriting the original file.
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: ThemeSynchronizer <MasterWorkbookPath> <TargetWorkbookPath1> [<TargetWorkbookPath2> ...]");
                return;
            }

            string masterPath = args[0];
            if (!File.Exists(masterPath))
            {
                Console.WriteLine($"Error: Master workbook not found at '{masterPath}'.");
                return;
            }

            // Load the master workbook which contains the desired theme.
            Workbook masterWorkbook;
            try
            {
                masterWorkbook = new Workbook(masterPath);
                Console.WriteLine($"Loaded master workbook: {masterPath}");
                Console.WriteLine($"Master theme name: {masterWorkbook.Theme}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load master workbook. Exception: {ex.Message}");
                return;
            }

            // Process each target workbook.
            for (int i = 1; i < args.Length; i++)
            {
                string targetPath = args[i];
                if (!File.Exists(targetPath))
                {
                    Console.WriteLine($"Warning: Target workbook not found at '{targetPath}'. Skipping.");
                    continue;
                }

                try
                {
                    Workbook targetWorkbook = new Workbook(targetPath);
                    Console.WriteLine($"\nProcessing target workbook: {targetPath}");
                    Console.WriteLine($"Original theme: {targetWorkbook.Theme}");

                    // Synchronize the theme from the master workbook.
                    targetWorkbook.CopyTheme(masterWorkbook);
                    Console.WriteLine("Theme copied from master workbook.");

                    // Verify that a known theme color matches after copying.
                    Color masterAccent1 = masterWorkbook.GetThemeColor(ThemeColorType.Accent1);
                    Color targetAccent1 = targetWorkbook.GetThemeColor(ThemeColorType.Accent1);
                    Console.WriteLine($"Master Accent1: {masterAccent1}");
                    Console.WriteLine($"Target Accent1 after copy: {targetAccent1}");

                    // Save the modified workbook (overwrite original).
                    targetWorkbook.Save(targetPath);
                    Console.WriteLine($"Saved synchronized workbook to: {targetPath}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error processing '{targetPath}': {ex.Message}");
                }
            }

            Console.WriteLine("\nTheme synchronization completed.");
        }
    }
}
