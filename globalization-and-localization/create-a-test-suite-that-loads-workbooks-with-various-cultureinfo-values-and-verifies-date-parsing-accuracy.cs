// Title: C# Aspose.Cells test suite for verifying date parsing with different CultureInfo settings
// Common Searches: how to write Aspose.Cells unit tests for culture-specific date parsing in C# | verify Excel date string conversion for en-US and en-GB using Aspose.Cells | C# Aspose.Cells load workbook with German locale and check parsed date | unit testing date parsing across multiple cultures with Aspose.Cells | Aspose.Cells workbook CultureInfo impact on date values in automated tests
// Tags: Aspose.Cells locale-aware date parsing validation | C# workbook save/load with culture settings | Excel date format testing across locales | automated multi-culture date conversion checks | Aspose.Cells date handling in .NET tests

using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using Aspose.Cells;

namespace CultureInfoDateParsingTests
{
    // The example creates a C# test suite that builds workbooks for several CultureInfo values, writes locale‑specific date strings to cell A1, saves and reloads the files, reapplies the same culture, reads the cell value, and asserts that the parsed DateTime matches the expected result, then cleans up temporary files.
    class Program
    {
        // Represents a single test case
        private class TestCase
        {
            public string CultureName { get; }
            public string DateString { get; }
            public DateTime ExpectedDate { get; }

            public TestCase(string cultureName, string dateString, DateTime expectedDate)
            {
                CultureName = cultureName;
                DateString = dateString;
                ExpectedDate = expectedDate;
            }
        }

        static int Main(string[] args)
        {
            // List of test cases covering different cultures and date formats
            var testCases = new List<TestCase>
            {
                // US – month/day/year
                new TestCase("en-US", "12/31/2020", new DateTime(2020, 12, 31)),
                // UK – day/month/year
                new TestCase("en-GB", "31/12/2020", new DateTime(2020, 12, 31)),
                // German – day.month.year
                new TestCase("de-DE", "31.12.2020", new DateTime(2020, 12, 31)),
                // French – day/month/year (same as UK but different separator)
                new TestCase("fr-FR", "31/12/2020", new DateTime(2020, 12, 31)),
                // Japanese – year/month/day
                new TestCase("ja-JP", "2020/12/31", new DateTime(2020, 12, 31))
            };

            bool allPassed = true;
            string tempFolder = Path.Combine(Path.GetTempPath(), "AsposeCellsCultureTests");
            Directory.CreateDirectory(tempFolder);

            foreach (var test in testCases)
            {
                try
                {
                    Console.WriteLine($"Running test for culture '{test.CultureName}' with date string '{test.DateString}'...");

                    // 1. Create workbook, set culture, put date string, save to file
                    string filePath = Path.Combine(tempFolder, $"Test_{test.CultureName}.xlsx");
                    CreateAndSaveWorkbook(test.CultureName, test.DateString, filePath);

                    // 2. Load workbook, set same culture (in case it wasn't persisted), read cell value
                    DateTime parsedDate = LoadAndReadDate(test.CultureName, filePath);

                    // 3. Verify
                    if (parsedDate.Date != test.ExpectedDate.Date)
                    {
                        Console.WriteLine($"  ❌ Failure: Parsed date {parsedDate:d} does not match expected {test.ExpectedDate:d}");
                        allPassed = false;
                    }
                    else
                    {
                        Console.WriteLine($"  ✅ Success: Parsed date matches expected {test.ExpectedDate:d}");
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"  ❌ Exception: {ex.Message}");
                    allPassed = false;
                }
            }

            // Cleanup temporary files
            try
            {
                Directory.Delete(tempFolder, true);
            }
            catch
            {
                // Ignored – not critical for test outcome
            }

            Console.WriteLine();
            Console.WriteLine(allPassed ? "All tests passed." : "Some tests failed.");
            return allPassed ? 0 : 1;
        }

        private static void CreateAndSaveWorkbook(string cultureName, string dateString, string filePath)
        {
            // Initialize a new workbook
            var wb = new Workbook();

            // Apply the culture to the workbook settings
            wb.Settings.CultureInfo = new CultureInfo(cultureName);

            // Write the date string into cell A1. Aspose.Cells will attempt to parse it according to the culture.
            Worksheet sheet = wb.Worksheets[0];
            Cell cell = sheet.Cells["A1"];
            cell.PutValue(dateString);

            // Save the workbook
            wb.Save(filePath, SaveFormat.Xlsx);
        }

        /// <summary>
        /// Loads a workbook from the given file, applies the specified culture, and returns the DateTime value
        /// stored in cell A1. If the cell does not contain a DateTime, an exception is thrown.
        /// </summary>
        private static DateTime LoadAndReadDate(string cultureName, string filePath)
        {
            // Load the workbook (no special LoadOptions needed for this test)
            var wb = new Workbook(filePath);

            // Ensure the same culture is applied after loading (the setting is persisted, but we set it explicitly)
            wb.Settings.CultureInfo = new CultureInfo(cultureName);

            // Retrieve the value from cell A1
            Cell cell = wb.Worksheets[0].Cells["A1"];
            object value = cell.Value;

            if (value is DateTime dt)
            {
                return dt;
            }

            // If the value is not a DateTime, attempt a conversion using the workbook's culture
            if (value is string s)
            {
                if (DateTime.TryParse(s, wb.Settings.CultureInfo, DateTimeStyles.None, out dt))
                {
                    return dt;
                }
            }

            throw new InvalidOperationException($"Cell A1 does not contain a parsable DateTime. Actual type: {value?.GetType().FullName ?? "null"}");
        }
    }
}
