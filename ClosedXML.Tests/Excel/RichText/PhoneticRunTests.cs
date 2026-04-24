using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.RichText
{
    [TestFixture]
    public class PhoneticRunTests
    {
        [Test(Description = "See #2622")]
        public void Load_shared_string_with_empty_phonetic_run_does_not_throw()
        {
            Assert.DoesNotThrow(() =>
            {
                TestHelper.LoadAndAssert((wb, ws) =>
                {
                    var cell = ws.Cell("A1");
                    Assert.AreEqual("Test", cell.GetText());
                }, @"Other\RichText\issue-2622-empty-phonetic-run.xlsx");
            });
        }
    }
}
