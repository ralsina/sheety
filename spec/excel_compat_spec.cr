require "./spec_helper"
require "../src/sheety"

# Pins the Excel-compatibility fixes from the function audit: text
# coercion, rounding mode, comparison ordering, blank handling, and the
# error contracts of FIND/SEARCH/REPT.
describe "Excel compatibility fixes" do
  div0 = Sheety::Functions::ErrorValue.new(Sheety::ExcelError::Div0)

  describe "number-to-text coercion" do
    it "renders whole numbers without a decimal part, like =5&\"x\"" do
      Sheety::Functions.text_join(BigFloat.new(5), "x").should eq("5x")
      Sheety::Functions.text_join("x", BigFloat.new(10)).should eq("x10")
      Sheety::Functions.text_join(BigFloat.new(5.5), "x").should eq("5.5x")
    end

    it "CONCAT renders whole numbers like Excel" do
      Sheety::Functions.concat([BigFloat.new(3), " items"]).should eq("3 items")
    end

    it "LEN of a whole number counts Excel-displayed digits" do
      Sheety::Functions.len(BigFloat.new(123)).should eq(3.0)
    end
  end

  describe "ROUND half-away-from-zero" do
    it "matches Excel for .5 ties" do
      Sheety::Functions.round(BigFloat.new(2.5), 0).should eq(BigFloat.new(3))
      Sheety::Functions.round(BigFloat.new(-2.5), 0).should eq(BigFloat.new(-3))
      Sheety::Functions.round(BigFloat.new(2.4), 0).should eq(BigFloat.new(2))
    end

    it "handles negative digit counts" do
      Sheety::Functions.round(BigFloat.new(25), -1).should eq(BigFloat.new(30))
    end
  end

  describe "string comparison" do
    it "is case-insensitive like Excel" do
      Sheety::Functions.eq("a", "A").should be_true
      Sheety::Functions.lt("apple", "BANANA").should be_true
    end
  end

  describe "cross-type comparison" do
    it "never equates numbers with logicals" do
      Sheety::Functions.eq(BigFloat.new(1), true).should be_false
    end

    it "orders numbers < text < logicals" do
      Sheety::Functions.gt(true, BigFloat.new(100)).should be_true
      Sheety::Functions.gt("z", BigFloat.new(100)).should be_true
      Sheety::Functions.gt(true, "z").should be_true
    end
  end

  describe "COUNTIF numeric criteria" do
    it "matches numeric cells by value, not display text" do
      range = [BigFloat.new(5), BigFloat.new(15)]
      Sheety::Functions.countif(range, "5").should eq(1.0)
      Sheety::Functions.countif(range, BigFloat.new(5)).should eq(1.0)
      Sheety::Functions.countif(range, "5.0").should eq(1.0)
    end
  end

  describe "AND/OR blank and text handling" do
    it "ignores blank cells inside ranges" do
      Sheety::Functions.and([BigFloat.new(1), "", BigFloat.new(2)]).should be_true
      Sheety::Functions.or(["", BigFloat.new(0)]).should be_false
    end

    it "ignores text inside ranges" do
      Sheety::Functions.and([BigFloat.new(1), "note"]).should be_true
    end

    it "yields #VALUE! when nothing is evaluable" do
      result = Sheety::Functions.and(["", ""])
      result.should eq(Sheety::Functions::ErrorValue.new(Sheety::ExcelError::Value))
    end

    it "still evaluates numbers (0 is FALSE)" do
      Sheety::Functions.and([BigFloat.new(1), BigFloat.new(0)]).should be_false
    end
  end

  describe "SUM over ranges ignores text" do
    it "does not coerce numeric text inside ranges" do
      Sheety::Functions.sum([BigFloat.new(1), "5", BigFloat.new(2)]).should eq(BigFloat.new(3))
    end

    it "still coerces direct scalar text arguments" do
      Sheety::Functions.sum(BigFloat.new(1), "5").should eq(BigFloat.new(6))
    end
  end

  describe "IF text conditions" do
    it "rejects non-logical text with #VALUE!" do
      result = Sheety::Functions.if("abc", "yes", "no")
      result.should eq(Sheety::Functions::ErrorValue.new(Sheety::ExcelError::Value))
    end

    it "accepts the text TRUE/FALSE like Excel" do
      Sheety::Functions.if("TRUE", "yes", "no").should eq("yes")
      Sheety::Functions.if("false", "yes", "no").should eq("no")
    end

    it "treats a blank cell as FALSE" do
      Sheety::Functions.if("", "yes", "no").should eq("no")
    end

    it "still coerces numbers (0 is FALSE)" do
      Sheety::Functions.if(BigFloat.new(3), "yes", "no").should eq("yes")
      Sheety::Functions.if(BigFloat.new(0), "yes", "no").should eq("no")
    end
  end

  describe "REPT error contract" do
    it "yields #VALUE! for a non-numeric count" do
      result = Sheety::Functions.rept("x", "abc")
      result.should eq(Sheety::Functions::ErrorValue.new(Sheety::ExcelError::Value))
    end

    it "still repeats and truncates fractional counts" do
      Sheety::Functions.rept("ab", BigFloat.new(2.9)).should eq("abab")
    end
  end

  describe "FIND/SEARCH error contract" do
    it "yields #VALUE! when the needle is not found" do
      result = Sheety::Functions.find("z", "abc")
      result.should eq(Sheety::Functions::ErrorValue.new(Sheety::ExcelError::Value))
    end

    it "yields #VALUE! for an out-of-range start" do
      Sheety::Functions.find("a", "abc", BigFloat.new(9)).should eq(Sheety::Functions::ErrorValue.new(Sheety::ExcelError::Value))
    end

    it "returns the start position for an empty needle" do
      Sheety::Functions.find("", "abc").should eq(1.0)
      Sheety::Functions.find("", "abc", BigFloat.new(2)).should eq(2.0)
    end

    it "propagates error operands" do
      result = Sheety::Functions.find(div0, "abc")
      result.should eq(div0)
    end
  end
end
