require "./spec_helper"
require "../src/sheety"
require "../src/sheety/croupier_helpers"

# Pins the minor-divergence cleanup pass: text function details, wildcard
# SEARCH, strict VALUE, DATEDIF borrowing, CEILING/FLOOR legacy sign
# rules, SUMIF error propagation, lookup blanks, and blank-cell numeric
# coercion.
describe "Excel compatibility polish" do
  bf = ->(x : Float64) { BigFloat.new(x, precision: 64) }
  div0 = Sheety::Functions::ErrorValue.new(Sheety::ExcelError::Div0)
  value_err = Sheety::Functions::ErrorValue.new(Sheety::ExcelError::Value)

  # Excel date serial for modern dates: days since 1900-01-01 plus 2 for
  # Excel's fake 1900-02-29. Round-trips with YEAR/MONTH/DAY/DATEDIF.
  serial = ->(year : Int32, month : Int32, day : Int32) do
    ((Time.utc(year, month, day) - Time.utc(1900, 1, 1)).total_days + 2).to_f
  end

  describe "TRIM" do
    it "collapses and trims spaces but keeps tabs and newlines" do
      Sheety::Functions.trim("  a   b  ").should eq("a b")
      Sheety::Functions.trim("a\tb").should eq("a\tb")
      Sheety::Functions.trim("a\nb").should eq("a\nb")
    end
  end

  describe "CLEAN" do
    it "removes all control characters including tabs and newlines" do
      Sheety::Functions.clean("a\tb\nc\rd\x01e").should eq("abcde")
    end
  end

  describe "PROPER" do
    it "capitalizes after any non-letter, like o'brien" do
      Sheety::Functions.proper("o'brien's corner").should eq("O'Brien'S Corner")
      Sheety::Functions.proper("hello world 42abc").should eq("Hello World 42Abc")
    end
  end

  describe "SEARCH wildcards" do
    it "supports * and ?" do
      Sheety::Functions.search("a*c", "xabcy").should eq(2.0)
      Sheety::Functions.search("b?t", "rabbit").should eq(4.0)
    end

    it "supports ~ escaping a literal wildcard" do
      Sheety::Functions.search("~*star", "a*star").should eq(2.0)
    end

    it "still does plain case-insensitive matching" do
      Sheety::Functions.search("ABC", "xabcx").should eq(2.0)
    end
  end

  describe "VALUE" do
    it "rejects trailing garbage" do
      Sheety::Functions.value_func("5abc").should eq(value_err)
      Sheety::Functions.value_func("").should eq(value_err)
    end

    it "parses thousands commas and percent" do
      format_result(Sheety::Functions.value_func("1,234")).should eq("1234")
      format_result(Sheety::Functions.value_func("50%")).should eq("0.5")
    end
  end

  describe "DATEDIF borrowing units" do
    it "YM accounts for the day of month" do
      # Jan 31 -> Mar 1: two months minus one (1 < 31) = 1
      Sheety::Functions.datedif(serial.call(2019, 1, 31),
        serial.call(2019, 3, 1), "YM").should eq(1.0)
    end

    it "MD borrows from the month before end" do
      # Jan 10 -> Jan 25: plain day difference
      Sheety::Functions.datedif(serial.call(2019, 1, 10),
        serial.call(2019, 1, 25), "MD").should eq(15.0)
      # Jan 31 -> Mar 5: 5 + 28 (Feb 2019) - 31 = 2
      Sheety::Functions.datedif(serial.call(2019, 1, 31),
        serial.call(2019, 3, 5), "MD").should eq(2.0)
    end

    it "YD anchors start's month/day in end's year" do
      # Mar 15 2018 -> Feb 10 2019: anchor Mar 15 2018 -> anchor Feb 10 2019? No:
      # anchor is Feb 10 2019, which is before end, so YD = Feb10 - Mar15(prev year cross)
      # = anchor Feb 10 2019 > end? no. end - anchor = 0? anchor Feb10 2019 vs end Feb10 2019 -> 0
      Sheety::Functions.datedif(serial.call(2018, 3, 15),
        serial.call(2019, 2, 10), "YD").should eq(332.0)
    end
  end

  describe "CEILING/FLOOR legacy sign rules" do
    it "CEILING with zero significance is 0" do
      Sheety::Functions.ceiling(bf.call(2.5), bf.call(0.0)).should eq(BigFloat.new(0))
    end

    it "CEILING rejects positive number with negative significance" do
      Sheety::Functions.ceiling(bf.call(2.5), bf.call(-2.0)).should eq(value_err)
    end

    it "CEILING negative number and significance rounds away from zero" do
      Sheety::Functions.ceiling(bf.call(-2.5), bf.call(-2.0)).should eq(-4.0)
    end

    it "CEILING negative number with positive significance rounds toward zero" do
      Sheety::Functions.ceiling(bf.call(-2.5), bf.call(2.0)).should eq(-2.0)
    end

    it "FLOOR with zero significance is #DIV/0!" do
      Sheety::Functions.floor(bf.call(2.5), bf.call(0.0)).should eq(div0)
    end

    it "FLOOR negative number with positive significance rounds toward zero" do
      Sheety::Functions.floor(bf.call(-2.5), bf.call(2.0)).should eq(-2.0)
    end

    it "FLOOR negative number and significance rounds away from zero stays multiple" do
      Sheety::Functions.floor(bf.call(-2.5), bf.call(-2.0)).should eq(-2.0)
    end
  end

  describe "RANDBETWEEN error code" do
    it "yields #VALUE! for non-numeric bounds" do
      Sheety::Functions.randbetween("a", bf.call(5.0)).should eq(value_err)
    end
  end

  describe "SUMIF error propagation" do
    it "propagates the error of a matched sum cell" do
      range = [BigFloat.new(1), BigFloat.new(2)]
      sum_range = [div0, BigFloat.new(5)]
      Sheety::Functions.sumif(range, ">0", sum_range).should eq(div0)
    end

    it "ignores errors in unmatched cells" do
      range = [BigFloat.new(1), BigFloat.new(2)]
      sum_range = [BigFloat.new(5), div0]
      Sheety::Functions.sumif(range, "<2", sum_range).should eq(5.0)
    end
  end

  describe "lookups of blank cells" do
    table = [[BigFloat.new(1), ""], [BigFloat.new(2), BigFloat.new(7)]]

    it "VLOOKUP shows a blank result cell as 0" do
      Sheety::Functions.vlookup(BigFloat.new(1), table, BigFloat.new(2), false).should eq(BigFloat.new(0))
    end

    it "INDEX shows a blank cell as 0" do
      Sheety::Functions.index_func(table, BigFloat.new(1), BigFloat.new(2)).should eq(BigFloat.new(0))
    end
  end

  describe "blank numeric coercion" do
    it "blank plus number is the number, like Excel" do
      result = bin_add("", BigFloat.new(1))
      format_result(result).should eq("1")
    end

    it "blank equals zero in comparisons" do
      Sheety::Functions.eq("", BigFloat.new(0)).should be_true
      Sheety::Functions.eq(BigFloat.new(0), "").should be_true
    end

    it "blank stays below text" do
      Sheety::Functions.lt("", "a").should be_true
    end

    it "COUNT does not count blanks" do
      Sheety::Functions.count([BigFloat.new(1), ""]).should eq(BigFloat.new(1))
    end

    it "YEAR propagates errors" do
      Sheety::Functions.year(div0).should eq(div0)
    end
  end
end

describe "DATE function" do
  bf = ->(x : Float64) { BigFloat.new(x, precision: 64) }

  it "returns the Excel serial" do
    # DATE(2019,1,31) = serial 43496; YEAR/MONTH/DAY round-trip it.
    result = Sheety::Functions.date_func(bf.call(2019.0), bf.call(1.0), bf.call(31.0))
    Sheety::Functions.year(result).should eq(2019.0)
    Sheety::Functions.month(result).should eq(1.0)
    Sheety::Functions.day(result).should eq(31.0)
  end

  it "rolls over out-of-range months like Excel" do
    result = Sheety::Functions.date_func(bf.call(2020.0), bf.call(14.0), bf.call(1.0))
    Sheety::Functions.year(result).should eq(2021.0)
    Sheety::Functions.month(result).should eq(2.0)
  end

  it "day 0 is the last day of the previous month" do
    result = Sheety::Functions.date_func(bf.call(2019.0), bf.call(3.0), bf.call(0.0))
    Sheety::Functions.day(result).should eq(28.0)
    Sheety::Functions.month(result).should eq(2.0)
  end

  it "dispatches through the generated task table" do
    gen = Sheety::CroupierGenerator.new
    gen.add_formula("C1", "=DATEDIF(DATE(2019,1,31), DATE(2019,3,1), \"YM\")", "Sheet1")
    source = gen.generate_source.entrypoint
    source.should contain("Sheety::Functions.date_func(")
    source.should_not contain("#NAME?")
  end
end

describe Sheety::CroupierHelpers do
  describe "#format_result Float64 normalization" do
    it "renders Float64 whole numbers without a decimal part" do
      format_result(2.0).should eq("2")
      format_result(2.5).should eq("2.5")
    end
  end
end
