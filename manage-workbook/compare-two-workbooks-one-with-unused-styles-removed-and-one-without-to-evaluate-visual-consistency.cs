// Title: Compare two Excel workbooks for visual consistency after removing unused styles with Aspose.Cells in C#
// Common Searches: C# render Excel worksheets to PNG and compare images with Aspose.Cells | Aspose.Cells remove unused styles and verify workbook appearance stays unchanged | Programmatically check visual differences between two .xlsx files in .NET | How to compare rendered Excel sheets byte by byte using Aspose.Cells | Validate that cleaning up the style pool does not affect Excel layout in C#
// Tags: Aspose.Cells visual workbook comparison | remove unused styles Aspose.Cells | render worksheet to PNG Aspose.Cells | byte array equality check C# | SheetRender image comparison .NET

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing;

// The example loads an original workbook, saves a control copy with all styles, creates a second copy, removes unused styles, and saves it. It then renders each worksheet of both files to high‑resolution PNG images using ImageOrPrintOptions and SheetRender, compares the resulting byte arrays sheet by sheet, and reports whether the visual appearance remains identical after the style cleanup.
class Program
{
    // Paths – adjust as needed
    private const string OriginalFile = "Original.xlsx";
    private const string WithUnusedStylesFile = "WithUnusedStyles.xlsx";
    private const string WithoutUnusedStylesFile = "WithoutUnusedStyles.xlsx";

    static void Main()
    {
        try
        {
            // Ensure the original workbook exists
            if (!File.Exists(OriginalFile))
            {
                Console.WriteLine($"Error: Original file '{OriginalFile}' not found.");
                return;
            }

            // 1. Load the original workbook
            Workbook originalWb = new Workbook(OriginalFile);

            // 2. Save a copy that keeps all styles (control)
            originalWb.Save(WithUnusedStylesFile, SaveFormat.Xlsx);
            Console.WriteLine($"Saved control workbook to '{WithUnusedStylesFile}'.");

            // 3. Create a second copy and remove unused styles
            Workbook cleanedWb = new Workbook(OriginalFile);
            int styleCountBefore = cleanedWb.CountOfStylesInPool;
            cleanedWb.RemoveUnusedStyles();
            int styleCountAfter = cleanedWb.CountOfStylesInPool;
            cleanedWb.Save(WithoutUnusedStylesFile, SaveFormat.Xlsx);
            Console.WriteLine($"Removed unused styles. Styles before: {styleCountBefore}, after: {styleCountAfter}.");
            Console.WriteLine($"Saved cleaned workbook to '{WithoutUnusedStylesFile}'.");

            // 4. Compare visual consistency
            bool areVisuallyIdentical = CompareWorkbooksVisually(WithUnusedStylesFile, WithoutUnusedStylesFile);
            Console.WriteLine($"Visual consistency result: {(areVisuallyIdentical ? "IDENTICAL" : "DIFFERENT")}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Unexpected error: {ex.Message}");
        }
    }

    private static bool CompareWorkbooksVisually(string fileA, string fileB)
    {
        try
        {
            // Verify both files exist before loading
            if (!File.Exists(fileA) || !File.Exists(fileB))
            {
                Console.WriteLine("One or both workbook files are missing.");
                return false;
            }

            Workbook wbA = new Workbook(fileA);
            Workbook wbB = new Workbook(fileB);

            if (wbA.Worksheets.Count != wbB.Worksheets.Count)
            {
                Console.WriteLine("Worksheet count mismatch.");
                return false;
            }

            // Rendering options – high quality to minimise false differences
            ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
            {
                ImageType = ImageType.Png,
                OnePagePerSheet = true,
                Transparent = false,
                HorizontalResolution = 150,
                VerticalResolution = 150
                // GridlineType and IsCellAutoFit are optional and omitted for compatibility
            };

            bool allMatch = true;

            for (int i = 0; i < wbA.Worksheets.Count; i++)
            {
                string sheetName = wbA.Worksheets[i].Name;

                using (MemoryStream msA = new MemoryStream())
                using (MemoryStream msB = new MemoryStream())
                {
                    // Render each worksheet separately
                    SheetRender srA = new SheetRender(wbA.Worksheets[i], imgOptions);
                    SheetRender srB = new SheetRender(wbB.Worksheets[i], imgOptions);

                    // Ensure page counts match
                    if (srA.PageCount != srB.PageCount)
                    {
                        Console.WriteLine($"Page count mismatch on sheet '{sheetName}'.");
                        allMatch = false;
                        continue;
                    }

                    // Render the first (and only) page to streams
                    srA.ToImage(0, msA);
                    srB.ToImage(0, msB);

                    // Compare the resulting byte arrays
                    byte[] bytesA = msA.ToArray();
                    byte[] bytesB = msB.ToArray();

                    if (!ByteArraysAreEqual(bytesA, bytesB, out string diffInfo))
                    {
                        Console.WriteLine($"Difference found on sheet '{sheetName}': {diffInfo}");
                        allMatch = false;
                    }
                    else
                    {
                        Console.WriteLine($"Sheet '{sheetName}' matches.");
                    }
                }
            }

            return allMatch;
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error during visual comparison: {ex.Message}");
            return false;
        }
    }

    // Compares two byte arrays; returns true if identical.
    private static bool ByteArraysAreEqual(byte[] a, byte[] b, out string diffInfo)
    {
        diffInfo = string.Empty;

        if (a.Length != b.Length)
        {
            diffInfo = $"Size mismatch ({a.Length} bytes vs {b.Length} bytes).";
            return false;
        }

        for (int i = 0; i < a.Length; i++)
        {
            if (a[i] != b[i])
            {
                diffInfo = $"Byte difference at position {i}.";
                return false;
            }
        }

        return true;
    }
}
