require "./spec_helper"
require "../src/sheety"
require "../src/sheety/croupier_helpers"

# Excel propagates error values through formulas: referencing an errored
# cell yields the error, and arithmetic, aggregates, comparisons and
# logical functions pass it through instead of masking it. These specs
# pin that behavior at the function level; the fetch-boundary conversion
# (error text -> ErrorValue) is tested through the CroupierHelpers specs.
describe "Excel error propagation" do
  div0 = Sheety::Functions::ErrorValue.new(Sheety::ExcelError::Div0)
  na = Sheety::Functions::ErrorValue.new(Sheety::ExcelError::Na)

  describe "aggregates" do
    it "SUM returns the first error in a range" do
      result = Sheety::Functions.sum([BigFloat.new(1), div0, na])
      result.should eq(div0)
    end

    it "SUM propagates scalars mixed with arrays" do
      result = Sheety::Functions.sum(BigFloat.new(1), [BigFloat.new(2), na], BigFloat.new(3))
      result.should eq(na)
    end

    it "AVERAGE returns the first error" do
      Sheety::Functions.average([BigFloat.new(2), na, div0]).should eq(na)
    end

    it "MIN and MAX return the first error" do
      Sheety::Functions.min([BigFloat.new(2), na]).should eq(na)
      Sheety::Functions.max([na, BigFloat.new(2)]).should eq(na)
    end

    it "MEDIAN returns the first error" do
      Sheety::Functions.median([BigFloat.new(2), div0]).should eq(div0)
    end

    it "STDEV and VAR return the first error" do
      Sheety::Functions.stdev([BigFloat.new(2), div0]).should eq(div0)
      Sheety::Functions.var_p([div0, BigFloat.new(2)]).should eq(div0)
    end

    it "COUNT ignores errors (Excel counts only numbers)" do
      Sheety::Functions.count([BigFloat.new(1), div0, "x"]).should eq(BigFloat.new(1))
    end

    it "COUNTA counts errors as non-blank cells" do
      Sheety::Functions.counta([BigFloat.new(1), div0, ""]).should eq(BigFloat.new(2))
    end
  end

  describe "comparisons" do
    it "eq with an error operand yields the error, not false" do
      Sheety::Functions.eq(BigFloat.new(1), div0).should eq(div0)
      Sheety::Functions.gt(div0, BigFloat.new(1)).should eq(div0)
      Sheety::Functions.le(BigFloat.new(1), na).should eq(na)
    end
  end

  describe "logical functions" do
    it "AND and OR propagate the first error" do
      Sheety::Functions.and([true, na]).should eq(na)
      Sheety::Functions.or([false, div0]).should eq(div0)
    end

    it "NOT propagates an error operand" do
      Sheety::Functions.not(na).should eq(na)
    end

    it "IF propagates an error condition" do
      Sheety::Functions.if(div0, "yes", "no").should eq(div0)
    end

    it "IF still returns the taken branch when an untaken branch holds an error" do
      result = Sheety::Functions.if(true, "ok", div0)
      result.should eq("ok")
    end

    it "IFS propagates an error condition but not an untaken branch value" do
      Sheety::Functions.ifs([div0, "a", true, "b"]).should eq(div0)
      Sheety::Functions.ifs([true, "b", false, div0]).should eq("b")
    end

    it "IFERROR returns the fallback for an error value" do
      Sheety::Functions.iferror(div0, "fallback").should eq("fallback")
      Sheety::Functions.iferror(na, 42.0).should eq(42.0)
    end

    it "IFERROR passes a non-error value through untouched" do
      Sheety::Functions.iferror("value", "fallback").should eq("value")
      Sheety::Functions.iferror(BigFloat.new(7), "fallback").should eq(BigFloat.new(7))
    end
  end

  describe "arithmetic helpers" do
    it "bin_add propagates an error operand as a typed value" do
      bin_add(div0, BigFloat.new(1)).should eq(div0)
      bin_add(BigFloat.new(1), div0).should eq(div0)
    end

    it "bin_div propagates the left error before the divide-by-zero check" do
      bin_div(div0, BigFloat.new(0)).should eq(div0)
    end

    it "bin_add yields #VALUE! for non-numeric operands, like Excel" do
      bin_add("banana", BigFloat.new(1)).should eq(Sheety::Functions.value)
    end

    it "unary_minus propagates an error operand" do
      unary_minus(na).should eq(na)
    end

    it "unary_minus on non-numeric text yields #VALUE!" do
      unary_minus("abc").should eq(Sheety::Functions.value)
    end

    it "unary_percent propagates an error operand" do
      unary_percent(div0).should eq(div0)
    end
  end

  describe "text functions" do
    it "concat propagates the first error instead of concatenating its text" do
      Sheety::Functions.concat(["x", na]).should eq(na)
    end

    it "text_join propagates an error operand" do
      Sheety::Functions.text_join("x", div0).should eq(div0)
    end

    it "len, upper and left propagate an error operand" do
      Sheety::Functions.len(div0).should eq(div0)
      Sheety::Functions.upper(na).should eq(na)
      Sheety::Functions.left(div0, BigFloat.new(1)).should eq(div0)
    end
  end

  describe "scalar math" do
    it "abs and sqrt pass an error operand through unchanged" do
      Sheety::Functions.abs(na).should eq(na)
      Sheety::Functions.sqrt(div0).should eq(div0)
    end
  end
end

describe Sheety::CroupierHelpers do
  describe "#fetch_cell error conversion" do
    it "converts a stored Excel error code into a typed ErrorValue" do
      Croupier::TaskManager.set("Sheet1!A1", "#DIV/0!")
      result = fetch_cell("Sheet1!A1")
      result.should be_a(Sheety::Functions::ErrorValue)
      result.should eq(Sheety::Functions::ErrorValue.new(Sheety::ExcelError::Div0))
    end

    it "keeps ordinary text as a String" do
      Croupier::TaskManager.set("Sheet1!A2", "#not an error")
      fetch_cell("Sheet1!A2").should eq("#not an error")
      Croupier::TaskManager.set("Sheet1!A3", "hello")
      fetch_cell("Sheet1!A3").should eq("hello")
    end

    it "propagates a stored error through fetch_cell_range" do
      Croupier::TaskManager.set("Sheet1!B1", "1")
      Croupier::TaskManager.set("Sheet1!B2", "#N/A")
      range = fetch_cell_range("Sheet1", "B", 1, "B", 2)
      range.size.should eq(2)
      range[0].should eq("1")
      range[1].should eq(Sheety::Functions::ErrorValue.new(Sheety::ExcelError::Na))
    end
  end
end
