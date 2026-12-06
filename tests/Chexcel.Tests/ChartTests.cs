using Chexcel.Charts;
using Xunit;

namespace Chexcel.Tests
{
    public class ChartTests
    {
        [Fact]
        public void ParsesSheetRefs()
        {
            var r = SheetRef.Parse("'Workings'!$I$13:$IN$13");
            Assert.Equal("Workings", r.Sheet);
            Assert.True(r.IsRow);
            Assert.Equal(240, r.Length);
            Assert.Equal("'Workings'!$I$13:$IN$13", r.Text);
            Assert.Equal("'Workings'!$J$13", r.Cell(2).Text);

            var c = SheetRef.Parse("B2:B10", "Calc");
            Assert.True(c.IsColumn);
            Assert.Equal("'Calc'!$B$2:$B$10", c.Text);
            Assert.Null(SheetRef.Parse("=A1+B1"));
            Assert.Equal("'R&D Costs'!$E$69", SheetRef.Parse("'R&D Costs'!E69").Text);
        }

        [Fact]
        public void DynamicFormulas()
        {
            var x = SheetRef.Parse("'Workings'!$I$13:$IN$13");
            Assert.Equal("='Workings'!$I$13:$IN$13", DynamicRanges.Formula(x, null));
            Assert.Equal("='Workings'!$I$13:INDEX('Workings'!$I$13:$IN$13,MAX(1,MIN(240,'Inputs'!$E$20)))",
                DynamicRanges.Formula(x, "'Inputs'!$E$20"));
            Assert.Equal("=INDEX('Workings'!$I$13:$IN$13,MAX(1,MIN(240,'Inputs'!$E$21))):INDEX('Workings'!$I$13:$IN$13,MIN(240,MAX(1,MIN(240,'Inputs'!$E$21))+MAX(1,MIN(240,'Inputs'!$E$20))-1))",
                DynamicRanges.Formula(x, "'Inputs'!$E$20", "'Inputs'!$E$21"));
            Assert.Equal("Chx_C3_S1", DynamicRanges.NameFor("C3", "S1"));
        }
    }
}
