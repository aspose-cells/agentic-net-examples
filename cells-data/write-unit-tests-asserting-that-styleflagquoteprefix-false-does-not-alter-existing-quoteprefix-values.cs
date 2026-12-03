// Title: C# unit test to verify that StyleFlag.QuotePrefix = false does not modify an existing quote‑prefix in Aspose.Cells
// Common Searches: Aspose.Cells C# unit test StyleFlag QuotePrefix false keep existing quote prefix | How to assert that SetStyle with StyleFlag does not change QuotePrefix in Aspose.Cells | C# example testing QuotePrefix preservation when applying bold style with StyleFlag | Aspose.Cells StyleFlag.FontBold true without affecting QuotePrefix unit test | Validate that StyleFlag.QuotePrefix true can clear a cell's quote prefix in Aspose.Cells
// Tags: Aspose.Cells StyleFlag QuotePrefix handling | C# unit testing Aspose.Cells style flags | SetStyle with StyleFlag preserving quote prefix | Bold font application without altering quote prefix Aspose.Cells | Clearing cell quote prefix using StyleFlag in Aspose.Cells

using System;
using Aspose.Cells;

namespace AsposeCellsQuotePrefixTests
{
    // Provides two C# unit tests for Aspose.Cells: one confirms that setting StyleFlag.QuotePrefix to false leaves an existing quote‑prefix unchanged while applying a bold font, and the other shows that enabling the flag allows the quote‑prefix to be cleared. A simple test runner executes and reports the results.
    public class QuotePrefixBehaviorTests
    {
        // Test: StyleFlag.QuotePrefix false should not change existing QuotePrefix
        public void StyleFlagQuotePrefixFalse_ShouldNotChangeExistingQuotePrefix()
        {
            try
            {
                // Arrange – create a workbook with a cell that already has a quote‑prefix
                var workbook = new Workbook();
                var worksheet = workbook.Worksheets[0];
                var cell = worksheet.Cells["A1"];

                // Put a value that starts with a single quote.
                // Aspose.Cells treats this as a text value with QuotePrefix = true.
                cell.PutValue("'12345");

                // Explicitly set the QuotePrefix flag via a style to be sure.
                var initialStyle = workbook.CreateStyle();
                initialStyle.QuotePrefix = true;
                cell.SetStyle(initialStyle);

                // Verify the initial condition.
                if (!cell.GetStyle().QuotePrefix)
                    throw new Exception("Pre‑condition failed: the cell should have QuotePrefix = true before the test.");

                // Act – apply a new style that changes another attribute (bold font)
                // while the StyleFlag.QuotePrefix is explicitly set to false.
                var newStyle = workbook.CreateStyle();
                newStyle.Font.IsBold = true;          // change something visible
                newStyle.QuotePrefix = false;         // ensure the style itself does NOT request a prefix

                var flag = new StyleFlag
                {
                    QuotePrefix = false,   // Do NOT apply QuotePrefix changes
                    FontBold = true        // Apply the bold change
                };

                cell.SetStyle(newStyle, flag);

                // Assert – the QuotePrefix should remain true, while the bold flag should be applied.
                var finalStyle = cell.GetStyle();

                if (!finalStyle.QuotePrefix)
                    throw new Exception("QuotePrefix was altered despite StyleFlag.QuotePrefix being false.");

                if (!finalStyle.Font.IsBold)
                    throw new Exception("The bold attribute was not applied even though StyleFlag.FontBold was true.");
            }
            catch (Exception ex)
            {
                throw new Exception("StyleFlagQuotePrefixFalse_ShouldNotChangeExistingQuotePrefix failed: " + ex.Message, ex);
            }
        }

        // Additional sanity check: when StyleFlag.QuotePrefix is true, the existing QuotePrefix can be cleared.
        public void StyleFlagQuotePrefixTrue_ShouldAllowChangingQuotePrefix()
        {
            try
            {
                var workbook = new Workbook();
                var cell = workbook.Worksheets[0].Cells["B2"];
                cell.PutValue("'ABC");
                var style = workbook.CreateStyle();
                style.QuotePrefix = true;
                cell.SetStyle(style);

                if (!cell.GetStyle().QuotePrefix)
                    throw new Exception("Initial QuotePrefix should be true.");

                // Now apply a style that sets QuotePrefix to false with flag true.
                var newStyle = workbook.CreateStyle();
                newStyle.QuotePrefix = false;

                var flag = new StyleFlag { QuotePrefix = true };
                cell.SetStyle(newStyle, flag);

                if (cell.GetStyle().QuotePrefix)
                    throw new Exception("QuotePrefix should have been cleared because StyleFlag.QuotePrefix was true.");
            }
            catch (Exception ex)
            {
                throw new Exception("StyleFlagQuotePrefixTrue_ShouldAllowChangingQuotePrefix failed: " + ex.Message, ex);
            }
        }
    }

    public class Program
    {
        // Simple test runner – executes test methods and reports results.
        public static int Main(string[] args)
        {
            var tests = new QuotePrefixBehaviorTests();
            int failures = 0;

            void RunTest(Action testMethod, string testName)
            {
                try
                {
                    testMethod();
                    Console.WriteLine($"{testName}: Passed");
                }
                catch (Exception ex)
                {
                    failures++;
                    Console.WriteLine($"{testName}: Failed - {ex.Message}");
                }
            }

            RunTest(tests.StyleFlagQuotePrefixFalse_ShouldNotChangeExistingQuotePrefix,
                    nameof(tests.StyleFlagQuotePrefixFalse_ShouldNotChangeExistingQuotePrefix));

            RunTest(tests.StyleFlagQuotePrefixTrue_ShouldAllowChangingQuotePrefix,
                    nameof(tests.StyleFlagQuotePrefixTrue_ShouldAllowChangingQuotePrefix));

            // Return 0 if all tests passed, otherwise non‑zero.
            return failures == 0 ? 0 : 1;
        }
    }
}
