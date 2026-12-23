require "big"
require "../errors"

module Sheety
  module Functions
    # Type alias for Excel cell values
    # BigFloat is used for arbitrary precision arithmetic where it matters (e.g. SUM),
    # while Float64 is accepted as the natural result of most math functions (Math.sqrt,
    # Random.rand, etc.) so we don't fight the standard library's numeric types.
    alias CellValue = BigFloat | Float64 | String | Bool | ErrorValue | RuntimeErrorValue?

    # Default precision for BigFloat operations (enough for most Excel use cases)
    DEFAULT_PRECISION = 64

    # Helper to convert to BigFloat with default precision
    private def self.to_big_float(value : CellValue, precision : Int = DEFAULT_PRECISION) : BigFloat?
      case value
      when BigFloat
        value
      when Float64, Int, Int32
        BigFloat.new(value.to_f, precision: precision)
      when String
        begin
          BigFloat.new(value, precision: precision)
        rescue
          nil
        end
      when Bool
        value ? BigFloat.new(1.0, precision: precision) : BigFloat.new(0.0, precision: precision)
      end
    end

    # Helper methods for date operations
    private struct TimeHelpers
      # Helper to add years to a Time
      def self.add_years(time : Time, years : Int32) : Time
        year = time.year + years
        month = time.month
        day = time.day

        # Handle Feb 29 on non-leap years
        if month == 2 && day == 29 && !leap_year?(year)
          day = 28
        end

        Time.utc(year, month, day, 0, 0, 0)
      end

      # Helper to add months to a Time
      def self.add_months(time : Time, months : Int32) : Time
        total_months = time.year * 12 + (time.month - 1) + months
        new_year = total_months // 12
        new_month = (total_months % 12) + 1

        day = time.day
        max_day = utc_days_in_month(new_year, new_month)
        day = max_day if day > max_day

        Time.utc(new_year, new_month, day, 0, 0, 0)
      end

      # Check if year is a leap year
      def self.leap_year?(year : Int32) : Bool
        (year % 4 == 0 && year % 100 != 0) || year % 400 == 0
      end

      # Get days in month
      def self.utc_days_in_month(year : Int32, month : Int32) : Int32
        case month
        when 1, 3, 5, 7, 8, 10, 12
          31
        when 4, 6, 9, 11
          30
        when 2
          leap_year?(year) ? 29 : 28
        else
          30
        end
      end
    end

    def self.utc_days_in_month(year : Int32, month : Int32) : Int32
      TimeHelpers.utc_days_in_month(year, month)
    end

    # Excel error value representation. Holds a typed ExcelError code so
    # invalid codes are unrepresentable; display text is produced by the
    # enum's #to_s.
    struct ErrorValue
      getter error : ExcelError

      def initialize(@error : ExcelError)
      end

      # Build from validated display text ("#N/A"). Raises on anything the
      # Excel error set doesn't cover.
      def initialize(text : String)
        parsed = ExcelError.from_code?(text)
        unless parsed
          raise FormulaError.new("Unknown Excel error code: #{text}")
        end
        @error = parsed
      end

      def to_s(io : IO) : Nil
        io << @error
      end

      def inspect(io : IO) : Nil
        io << "<Error " << @error << ">"
      end
    end

    # A formula task that crashed at runtime — as opposed to Excel-domain
    # errors, which are ErrorValue and never raise. Wrapping the exception
    # in a CellValue keeps it typed through format_result (the single
    # choke point where values become display text) instead of the
    # generated code assembling "#ERROR: ..." strings inline.
    struct RuntimeErrorValue
      getter exception : Exception

      def initialize(@exception : Exception)
      end

      def to_s(io : IO) : Nil
        io << "#ERROR: " << (@exception.message || "Unknown error")
      end
    end

    # Create common Excel errors
    def self.div0 : ErrorValue
      ErrorValue.new(ExcelError::Div0)
    end

    def self.value : ErrorValue
      ErrorValue.new(ExcelError::Value)
    end

    def self.ref : ErrorValue
      ErrorValue.new(ExcelError::Ref)
    end

    def self.name : ErrorValue
      ErrorValue.new(ExcelError::Name)
    end

    def self.num : ErrorValue
      ErrorValue.new(ExcelError::Num)
    end

    # Excel's MIN/MAX of an empty set is 0, not an error.
    def self.zero : CellValue
      BigFloat.new(0.0, precision: DEFAULT_PRECISION)
    end

    def self.na : ErrorValue
      ErrorValue.new(ExcelError::Na)
    end

    # Helper to extract numeric values from cell values. Only real numbers
    # count: Excel ignores text and booleans inside ranges (SUM over a
    # range containing the text "5" sums nothing for that cell), unlike
    # direct scalar arguments which SUM coerces via to_float.
    private def self.extract_numbers(values : Array(CellValue)) : Array(BigFloat)
      result = [] of BigFloat
      values.each do |v|
        case v
        when BigFloat
          result << v
        when Float64
          result << BigFloat.new(v)
        end
      end
      result
    end

    # Helper to extract all values excluding errors
    private def self.extract_values(values : Array(CellValue)) : Array(CellValue)
      values.reject(ErrorValue)
    end

    # Helper to convert cell value to string
    def self.to_string(value : CellValue) : String
      case value
      when String     then value
      when BigFloat   then whole_or_string(value)
      when Float64    then whole_or_string(value)
      when Bool       then value ? "TRUE" : "FALSE"
      when ErrorValue then value.to_s
      when Nil        then ""
      else
        ""
      end
    end

    # Excel shows whole numbers without a decimal part: =5&"x" is "5x",
    # not "5.0x". BigFloat#to_s always renders "5.0", so normalize here —
    # this is the single coercion point for number-to-text (concatenation,
    # CONCAT, LEN, COUNTIF criteria, ...). Overflow-safe: BigFloat#to_i
    # raises past Int32, so compare against #floor and use BigInt output.
    private def self.whole_or_string(num : BigFloat | Float64) : String
      big = BigFloat.new(num)
      return big.to_s unless big.finite?
      big == big.floor ? big.to_big_i.to_s : big.to_s
    end

    # Helper to convert cell value to BigFloat. A blank cell fetches as ""
    # and Excel coerces blanks to 0 in numeric contexts (=A1+1 with blank
    # A1 is 1, ABS(blank) is 0), so "" becomes zero here.
    def self.to_float(value : CellValue) : BigFloat?
      case value
      when BigFloat
        value
      when Float64
        BigFloat.new(value)
      when String
        return zero_num if value.empty?
        begin
          BigFloat.new(value)
        rescue
          nil
        end
      when Bool
        value ? BigFloat.new(1.0, precision: DEFAULT_PRECISION) : BigFloat.new(0.0, precision: DEFAULT_PRECISION)
      end
    end

    private def self.zero_num
      BigFloat.new(0.0, precision: DEFAULT_PRECISION)
    end

    # Excel shows a blank result cell (fetched as "") as 0 through the
    # lookup functions: =VLOOKUP(...) over an empty cell displays 0.
    private def self.blank_as_zero(value : CellValue) : CellValue
      if value.is_a?(String) && value.empty?
        zero_num
      else
        value
      end
    end

    # Math functions

    # Flatten mixed arguments into a single array of cell values: scalars
    # are appended, arrays are concatenated. Used by the code generator for
    # functions that conceptually take a flat list of values but may receive
    # any mix of cell references and ranges (AND, OR, CONCAT, IFS, MEDIAN,
    # STDEV, ...). Mirrors the argument handling of the sum overloads.
    def self.flatten(*values : CellValue | Array(CellValue)) : Array(CellValue)
      result = Array(CellValue).new
      values.each do |value|
        if value.is_a?(Array)
          result.concat(value)
        else
          result << value
        end
      end
      result
    end

    # Zero-argument overload so degenerate formulas like =AND() still compile.
    def self.flatten : Array(CellValue)
      [] of CellValue
    end

    # The first Excel error in the given values (looking through nested
    # arrays), or nil. Excel propagates errors through arithmetic,
    # aggregates, comparisons and logical functions, so most entry points
    # start with a first_error check. COUNT and COUNTA deliberately do
    # not: Excel's COUNT ignores errors and COUNTA counts them.
    private def self.first_error(values : Enumerable) : ErrorValue?
      values.each do |value|
        case value
        when ErrorValue
          return value
        when Array
          if nested = first_error(value)
            return nested
          end
        end
      end
      nil
    end

    # The & operator: Excel propagates an error operand instead of
    # concatenating its display text.
    def self.text_join(left : CellValue, right : CellValue) : CellValue
      if error = first_error([left, right])
        return error
      end
      to_string(left) + to_string(right)
    end

    # SUM: Adds all numbers - generic version that handles mixed types
    private def self.sum_impl(*args : CellValue | Array(CellValue)) : BigFloat
      all_numbers = Array(BigFloat).new
      args.each do |arg|
        case arg
        when Array
          all_numbers.concat(extract_numbers(arg))
        else
          if num = to_float(arg)
            all_numbers << num
          end
        end
      end
      all_numbers.sum
    end

    # SUM: Multiple arguments (arrays and/or scalars mixed)
    def self.sum(*values : CellValue | Array(CellValue)) : CellValue
      if error = first_error(values)
        return error
      end
      sum_impl(*values)
    end

    # SUM: Multiple arrays only
    def self.sum(*values : Array(CellValue)) : CellValue
      if error = first_error(values)
        return error
      end
      all_numbers = Array(BigFloat).new
      values.each do |arr|
        all_numbers.concat(extract_numbers(arr))
      end
      all_numbers.sum
    end

    # SUM: Single array overload for backward compatibility
    def self.sum(values : Array(CellValue)) : CellValue
      if error = first_error(values)
        return error
      end
      numbers = extract_numbers(values)
      numbers.sum
    end

    # AVERAGE: Generic version that handles mixed types
    private def self.average_impl(*args : CellValue | Array(CellValue)) : CellValue
      all_numbers = Array(BigFloat).new
      args.each do |arg|
        case arg
        when Array
          all_numbers.concat(extract_numbers(arg))
        else
          if num = to_float(arg)
            all_numbers << num
          end
        end
      end
      return div0 if all_numbers.empty?
      all_numbers.sum / all_numbers.size
    end

    # AVERAGE: Multiple arguments (arrays and/or scalars mixed)
    def self.average(*values : CellValue | Array(CellValue)) : CellValue
      if error = first_error(values)
        return error
      end
      average_impl(*values)
    end

    # AVERAGE: Multiple arrays only
    def self.average(*values : Array(CellValue)) : CellValue
      if error = first_error(values)
        return error
      end
      all_numbers = Array(BigFloat).new
      values.each do |arr|
        all_numbers.concat(extract_numbers(arr))
      end
      return div0 if all_numbers.empty?
      all_numbers.sum / all_numbers.size
    end

    # AVERAGE: Single array overload for backward compatibility
    def self.average(values : Array(CellValue)) : CellValue
      if error = first_error(values)
        return error
      end
      numbers = extract_numbers(values)
      return div0 if numbers.empty?
      numbers.sum / numbers.size
    end

    # MIN: Generic version that handles mixed types
    private def self.min_impl(*args : CellValue | Array(CellValue)) : CellValue
      all_numbers = Array(BigFloat).new
      args.each do |arg|
        case arg
        when Array
          all_numbers.concat(extract_numbers(arg))
        else
          if num = to_float(arg)
            all_numbers << num
          end
        end
      end
      return zero if all_numbers.empty?
      all_numbers.min
    end

    # MIN: Multiple arguments (arrays and/or scalars mixed)
    def self.min(*values : CellValue | Array(CellValue)) : CellValue
      if error = first_error(values)
        return error
      end
      min_impl(*values)
    end

    # MIN: Multiple arrays only
    def self.min(*values : Array(CellValue)) : CellValue
      if error = first_error(values)
        return error
      end
      all_numbers = Array(BigFloat).new
      values.each do |arr|
        all_numbers.concat(extract_numbers(arr))
      end
      return zero if all_numbers.empty?
      all_numbers.min
    end

    # MIN: Single array overload for backward compatibility
    def self.min(values : Array(CellValue)) : CellValue
      if error = first_error(values)
        return error
      end
      numbers = extract_numbers(values)
      return zero if numbers.empty?
      numbers.min
    end

    # MAX: Generic version that handles mixed types
    private def self.max_impl(*args : CellValue | Array(CellValue)) : CellValue
      all_numbers = Array(BigFloat).new
      args.each do |arg|
        case arg
        when Array
          all_numbers.concat(extract_numbers(arg))
        else
          if num = to_float(arg)
            all_numbers << num
          end
        end
      end
      return zero if all_numbers.empty?
      all_numbers.max
    end

    # MAX: Multiple arguments (arrays and/or scalars mixed)
    def self.max(*values : CellValue | Array(CellValue)) : CellValue
      if error = first_error(values)
        return error
      end
      max_impl(*values)
    end

    # MAX: Multiple arrays only
    def self.max(*values : Array(CellValue)) : CellValue
      if error = first_error(values)
        return error
      end
      all_numbers = Array(BigFloat).new
      values.each do |arr|
        all_numbers.concat(extract_numbers(arr))
      end
      return zero if all_numbers.empty?
      all_numbers.max
    end

    # MAX: Single array overload for backward compatibility
    def self.max(values : Array(CellValue)) : CellValue
      if error = first_error(values)
        return error
      end
      numbers = extract_numbers(values)
      return zero if numbers.empty?
      numbers.max
    end

    # COUNT: Generic version that handles mixed types. Excel COUNT counts
    # numbers only: a blank cell (fetched as "") is not counted, even
    # though it coerces to 0 in arithmetic.
    private def self.count_impl(*args : CellValue | Array(CellValue)) : BigFloat
      count = 0
      args.each do |arg|
        case arg
        when Array
          count += extract_numbers(arg).size
        else
          if arg.is_a?(String) && arg.empty?
            next
          end
          count += 1 if to_float(arg)
        end
      end
      count.to_f
    end

    # COUNT: Multiple arguments (arrays and/or scalars mixed)
    def self.count(*values : CellValue | Array(CellValue)) : CellValue
      count_impl(*values)
    end

    # COUNT: Multiple arrays only
    def self.count(*values : Array(CellValue)) : CellValue
      count = 0
      values.each do |arr|
        count += extract_numbers(arr).size
      end
      count.to_f
    end

    # COUNT: Single array overload for backward compatibility
    def self.count(values : Array(CellValue)) : CellValue
      extract_numbers(values).size.to_f
    end

    # ROUND: Rounds a number to a specified number of digits. Excel rounds
    # halves away from zero (ROUND(2.5,0)=3, ROUND(-2.5,0)=-3); Crystal's
    # built-in round is half-to-even, hence the explicit helper.
    def self.round(value : CellValue, digits : CellValue = 0.0) : CellValue
      if error = first_error([value, digits])
        return error
      end
      num = to_float(value)
      d = to_float(digits) || BigFloat.new(0)
      return Sheety::Functions.value if num.nil?
      excel_round(num, d.to_i)
    end

    private def self.excel_round(num : BigFloat, digits : Int32) : BigFloat
      ten = BigFloat.new(10.0, precision: DEFAULT_PRECISION)
      half = BigFloat.new(0.5, precision: DEFAULT_PRECISION)
      if digits >= 0
        factor = ten ** digits # exact: integer power of ten
        scaled = num * factor
        rounded = (scaled.abs + half).floor
        rounded * (scaled < 0 ? -1 : 1) / factor
      else
        factor = ten ** (-digits) # exact: integer power of ten
        scaled = num / factor
        rounded = (scaled.abs + half).floor
        rounded * (scaled < 0 ? -1 : 1) * factor
      end
    end

    # ABS: Returns the absolute value of a number
    def self.abs(value : CellValue) : CellValue
      if error = first_error([value])
        return error
      end
      num = to_float(value)
      return Sheety::Functions.value if num.nil?
      num.abs
    end

    # POWER: Returns the result of a number raised to a power
    def self.power(base : CellValue, exponent : CellValue) : CellValue
      if error = first_error([base, exponent])
        return error
      end
      b = to_float(base)
      e = to_float(exponent)
      return Sheety::Functions.value if b.nil?
      return Sheety::Functions.value if e.nil?

      # For integer exponents, use BigFloat's ** operator
      if e == e.to_i
        b ** e.to_i
      else
        # For non-integer exponents, convert to Float and use ** operator
        BigFloat.new(b.to_f ** e.to_f, precision: 64)
      end
    end

    # SQRT: Returns the square root of a number
    def self.sqrt(value : CellValue) : CellValue
      if error = first_error([value])
        return error
      end
      num = to_float(value)
      return Sheety::Functions.value if num.nil?
      # Local `num` shadows the #NUM! helper, hence the explicit receiver.
      return Sheety::Functions.num if num < 0
      Math.sqrt(num)
    end

    # MOD: Returns the remainder after division
    def self.mod(number : CellValue, divisor : CellValue) : CellValue
      if error = first_error([number, divisor])
        return error
      end
      n = to_float(number)
      d = to_float(divisor)
      return value if n.nil? || d.nil?
      return div0 if d == 0
      n % d
    end

    # INT: Rounds a number down to the nearest integer
    def self.int(value : CellValue) : CellValue
      if error = first_error([value])
        return error
      end
      num = to_float(value)
      return Sheety::Functions.value if num.nil?
      num.floor.to_f
    end

    # Logical functions

    # IF: Specifies a logical test to perform
    def self.if(condition : CellValue, true_value : CellValue, false_value : CellValue) : CellValue
      if error = first_error([condition])
        return error
      end
      cond = excel_condition(condition)
      return cond if cond.is_a?(ErrorValue)
      return true_value if cond
      false_value
    end

    # IFERROR: Returns value_if_error when value evaluates to an Excel
    # error (#N/A, #VALUE!, ...), value otherwise. Typed error propagation
    # makes this a plain value check: every error path — a division, a
    # range containing an errored cell, an unresolvable name — surfaces
    # here as an ErrorValue rather than a crash or its display text.
    def self.iferror(value : CellValue, value_if_error : CellValue) : CellValue
      value.is_a?(ErrorValue) ? value_if_error : value
    end

    # Helper to convert cell value to boolean
    private def self.to_bool(value : CellValue) : Bool?
      case value
      when Bool     then value
      when BigFloat then value != BigFloat.new(0.0, precision: DEFAULT_PRECISION)
      when Float64  then value != 0.0
      when String   then !value.empty?
      end
    end

    # Excel's logical-condition coercion, used where a condition must be a
    # real logical: IF/IFS/NOT. Booleans and numbers pass through (0 is
    # FALSE), a blank cell is FALSE, the text "TRUE"/"FALSE" is accepted,
    # and any other text is #VALUE! — Excel does not take =IF("abc",...)
    # as truthy.
    private def self.excel_condition(value : CellValue) : Bool | ErrorValue
      return value if value.is_a?(Bool)
      return false if value.nil?
      return value != BigFloat.new(0.0, precision: DEFAULT_PRECISION) if value.is_a?(BigFloat)
      return value != 0.0 if value.is_a?(Float64)
      if value.is_a?(String)
        return false if value.empty?
        lowered = value.downcase
        return true if lowered == "true"
        return false if lowered == "false"
      end
      Sheety::Functions.value
    end

    # AND: Returns TRUE if all arguments are TRUE. Like Excel, blank cells
    # and text inside ranges are ignored: only booleans and numbers are
    # evaluated. If nothing evaluable remains, Excel gives #VALUE!.
    def self.and(values : Array(CellValue)) : CellValue
      if error = first_error(values)
        return error
      end
      logical = values.select { |v| v.is_a?(Bool) || v.is_a?(BigFloat) || v.is_a?(Float64) }
      return value if logical.empty?
      logical.all? do |v|
        case v
        when Bool     then v
        when BigFloat then v != BigFloat.new(0.0, precision: DEFAULT_PRECISION)
        when Float64  then v != 0.0
        else               false
        end
      end
    end

    # OR: Returns TRUE if any argument is TRUE. Same blank/text handling as AND.
    def self.or(values : Array(CellValue)) : CellValue
      if error = first_error(values)
        return error
      end
      logical = values.select { |v| v.is_a?(Bool) || v.is_a?(BigFloat) || v.is_a?(Float64) }
      return value if logical.empty?
      logical.any? do |v|
        case v
        when Bool     then v
        when BigFloat then v != BigFloat.new(0.0, precision: DEFAULT_PRECISION)
        when Float64  then v != 0.0
        else               false
        end
      end
    end

    # NOT: Reverses the logic of its argument
    def self.not(value : CellValue) : CellValue
      if error = first_error([value])
        return error
      end
      cond = excel_condition(value)
      return cond if cond.is_a?(ErrorValue)
      !cond
    end

    # Text functions

    # CONCAT: Joins several text strings into one text string (supports multiple arrays)
    def self.concat(*values : Array(CellValue)) : CellValue
      if error = first_error(values)
        return error
      end
      values.flat_map { |array| array.map { |value| to_string(value) } }.join
    end

    # CONCAT: Single array overload for backward compatibility
    def self.concat(values : Array(CellValue)) : CellValue
      if error = first_error(values)
        return error
      end
      values.map { |v| to_string(v) }.join
    end

    # LEFT: Returns the specified number of characters from the start of a text string
    def self.left(text : CellValue, num_chars : CellValue = 1.0) : CellValue
      if error = first_error([text, num_chars])
        return error
      end
      str = to_string(text)
      n = to_float(num_chars) || 1.0
      return value if n < 0
      str[0...(n.to_i)]
    end

    # RIGHT: Returns the specified number of characters from the end of a text string
    def self.right(text : CellValue, num_chars : CellValue = 1.0) : CellValue
      if error = first_error([text, num_chars])
        return error
      end
      str = to_string(text)
      n = to_float(num_chars) || 1.0
      return value if n < 0
      return "" if n == 0
      # Asking for more characters than there are yields the whole string.
      return str if n > str.size
      str[-(n.to_i)..]
    end

    # MID: Returns a specific number of characters from a text string starting at a specified position
    def self.mid(text : CellValue, start_num : CellValue, num_chars : CellValue) : CellValue
      if error = first_error([text, start_num, num_chars])
        return error
      end
      str = to_string(text)
      start = to_float(start_num) || 1.0
      n = to_float(num_chars) || 0.0
      return "" if start < 1
      start_idx = (start.to_i - 1)
      return "" if start_idx >= str.size
      str[start_idx...(start_idx + n.to_i)]
    end

    # LEN: Returns the number of characters in a text string
    def self.len(text : CellValue) : CellValue
      if error = first_error([text])
        return error
      end
      to_string(text).size.to_f
    end

    # UPPER: Converts text to uppercase
    def self.upper(text : CellValue) : CellValue
      if error = first_error([text])
        return error
      end
      to_string(text).upcase
    end

    # LOWER: Converts text to lowercase
    def self.lower(text : CellValue) : CellValue
      if error = first_error([text])
        return error
      end
      to_string(text).downcase
    end

    # TRIM: Removes spaces (char 32 only — Excel leaves tabs and newlines
    # alone) except for single spaces between words
    def self.trim(text : CellValue) : CellValue
      if error = first_error([text])
        return error
      end
      to_string(text).gsub(/ +/, " ").strip(" ")
    end

    # Comparison functions

    # Equality test
    def self.eq(left : CellValue, right : CellValue) : CellValue
      if error = first_error([left, right])
        return error
      end
      result = compare_values(left, right)
      result == 0
    end

    # Inequality test
    def self.ne(left : CellValue, right : CellValue) : CellValue
      if error = first_error([left, right])
        return error
      end
      result = compare_values(left, right)
      result.nil? ? false : result != 0
    end

    # Less than
    def self.lt(left : CellValue, right : CellValue) : CellValue
      if error = first_error([left, right])
        return error
      end
      result = compare_values(left, right)
      result.nil? ? false : result < 0
    end

    # Less than or equal
    def self.le(left : CellValue, right : CellValue) : CellValue
      if error = first_error([left, right])
        return error
      end
      result = compare_values(left, right)
      result.nil? ? false : result <= 0
    end

    # Greater than
    def self.gt(left : CellValue, right : CellValue) : CellValue
      if error = first_error([left, right])
        return error
      end
      result = compare_values(left, right)
      result.nil? ? false : result > 0
    end

    # Greater than or equal
    def self.ge(left : CellValue, right : CellValue) : CellValue
      if error = first_error([left, right])
        return error
      end
      result = compare_values(left, right)
      result.nil? ? false : result >= 0
    end

    # Helper to compare two cell values
    # Returns -1 if left < right, 0 if equal, 1 if left > right
    # Callers propagate error operands before reaching here; a comparison
    # that still sees an error (SWITCH) treats them as equal, as before.
    #
    # Excel's ordering rules: numbers < text < logicals, cross-type values
    # are never equal (=1=TRUE is FALSE), and string comparison is
    # case-insensitive (="a"="A" is TRUE).
    private def self.compare_values(left : CellValue, right : CellValue) : Int32?
      # Handle errors (defensive: SWITCH compares raw values)
      return 0 if left.is_a?(ErrorValue) || right.is_a?(ErrorValue)

      case {left, right}
      when {Bool, Bool}
        return (left ? 1 : 0) <=> (right ? 1 : 0)
      when {Bool, _}
        return 1 # logicals compare greater than numbers and text
      when {_, Bool}
        return -1
      end

      left_num = to_float(left) unless left.is_a?(String)
      right_num = to_float(right) unless right.is_a?(String)
      # A blank (fetched as "") equals 0 like Excel, but stays below text.
      if left.is_a?(String) && left.empty? && right_num
        return zero_num <=> right_num
      end
      if right.is_a?(String) && right.empty? && left_num
        return left_num <=> zero_num
      end
      return left_num <=> right_num if left_num && right_num

      case {left, right}
      when {BigFloat, String}, {Float64, String}
        -1 # Numbers are always less than strings in Excel
      when {String, BigFloat}, {String, Float64}
        1
      when {String, String}
        left.downcase <=> right.downcase
      else
        0
      end
    end

    # Additional statistical functions

    # COUNTA: Counts how many values are in the list of arguments (non-empty)
    def self.counta(values : Array(CellValue)) : CellValue
      values.count { |value| !(value.nil? || (value.is_a?(String) && value.empty?)) }.to_f
    end

    # MEDIAN: Returns the median of the given numbers
    def self.median(values : Array(CellValue)) : CellValue
      if error = first_error(values)
        return error
      end
      numbers = extract_numbers(values)
      return num if numbers.empty?
      return numbers[0] if numbers.size == 1

      sorted = numbers.sort
      mid = sorted.size // 2

      if sorted.size.odd?
        sorted[mid]
      else
        (sorted[mid - 1] + sorted[mid]) / 2.0
      end
    end

    # STDEV.S: Estimates standard deviation based on a sample
    def self.stdev(values : Array(CellValue)) : CellValue
      if error = first_error(values)
        return error
      end
      numbers = extract_numbers(values)
      return div0 if numbers.size < 2
      return 0.0 if numbers.size == 1

      mean = numbers.sum / numbers.size
      variance = numbers.sum { |number| (number - mean) ** 2 } / (numbers.size - 1)
      Math.sqrt(variance)
    end

    # STDEV.P: Calculates standard deviation based on entire population
    def self.stdev_p(values : Array(CellValue)) : CellValue
      if error = first_error(values)
        return error
      end
      numbers = extract_numbers(values)
      return div0 if numbers.empty?

      mean = numbers.sum / numbers.size
      variance = numbers.sum { |number| (number - mean) ** 2 } / numbers.size
      Math.sqrt(variance)
    end

    # VAR.S: Estimates variance based on a sample
    def self.var_s(values : Array(CellValue)) : CellValue
      if error = first_error(values)
        return error
      end
      numbers = extract_numbers(values)
      return div0 if numbers.size < 2

      mean = numbers.sum / numbers.size
      numbers.sum { |number| (number - mean) ** 2 } / (numbers.size - 1)
    end

    # VAR.P: Calculates variance based on entire population
    def self.var_p(values : Array(CellValue)) : CellValue
      if error = first_error(values)
        return error
      end
      numbers = extract_numbers(values)
      return div0 if numbers.empty?

      mean = numbers.sum / numbers.size
      numbers.sum { |number| (number - mean) ** 2 } / numbers.size
    end

    # Additional math functions

    # CEILING: Rounds number up to nearest multiple of significance,
    # Excel-legacy rules: zero significance gives 0, a positive number
    # with negative significance is #NUM!, and negative numbers round
    # away from zero with negative significance (CEILING(-2.5,-2)=-4) but
    # toward zero with positive significance (CEILING(-2.5,2)=-2).
    def self.ceiling(number : CellValue, significance : CellValue = 1.0) : CellValue
      num = to_float(number)
      sig = to_float(significance)
      return value if num.nil? || sig.nil?
      return zero_num if sig == 0
      return value if num > 0 && sig < 0

      (num / sig).ceil * sig
    end

    # FLOOR: Rounds number down to nearest multiple of significance,
    # Excel-legacy rules: zero significance is #DIV/0!, a positive number
    # with negative significance is #NUM!, and negative numbers round
    # toward zero with positive significance (FLOOR(-2.5,2)=-2) but away
    # with negative (FLOOR(-2.5,-2)=-4).
    def self.floor(number : CellValue, significance : CellValue = 1.0) : CellValue
      num = to_float(number)
      sig = to_float(significance)
      return value if num.nil? || sig.nil?
      return div0 if sig == 0
      return value if num > 0 && sig < 0

      if num < 0 && sig > 0
        # Toward zero: standard floor would overshoot past the multiple.
        (num / sig).trunc.to_f * sig
      else
        (num / sig).floor.to_f * sig
      end
    end

    # ROUNDUP: Rounds number up away from zero
    def self.roundup(number : CellValue, digits : CellValue = 0.0) : CellValue
      num = to_float(number)
      d = to_float(digits) || 0.0
      return number if num.nil?

      multiplier = 10.0 ** d
      if num >= 0
        (num * multiplier).ceil.to_f / multiplier
      else
        (num * multiplier).floor.to_f / multiplier
      end
    end

    # ROUNDDOWN: Rounds number down toward zero
    def self.rounddown(number : CellValue, digits : CellValue = 0.0) : CellValue
      num = to_float(number)
      d = to_float(digits) || 0.0
      return number if num.nil?

      multiplier = 10.0 ** d
      if num >= 0
        (num * multiplier).floor.to_f / multiplier
      else
        (num * multiplier).ceil.to_f / multiplier
      end
    end

    # RAND: Returns a random number between 0 and 1
    def self.rand : CellValue
      ::Random.rand.to_f
    end

    # RANDBETWEEN: Returns random integer between two numbers
    def self.randbetween(bottom : CellValue, top : CellValue) : CellValue
      b = to_float(bottom)
      t = to_float(top)
      return Sheety::Functions.value if b.nil? || t.nil?
      return num if b > t

      ::Random.rand(b.to_i..t.to_i).to_f
    end

    # Additional text functions

    # FIND: Returns starting position of one text string within another (case-sensitive).
    # Excel's error contract: an empty needle returns start_num, and a
    # failed match or out-of-range start is #VALUE! (not #NUM!).
    def self.find(find_text : CellValue, within_text : CellValue, start_num : CellValue = 1.0) : CellValue
      if error = first_error([find_text, within_text, start_num])
        return error
      end
      find = to_string(find_text)
      within = to_string(within_text)
      start = to_float(start_num) || 1.0

      return start.to_f if find.empty?
      return value if start < 1 || start > within.size

      pos = within[(start.to_i - 1)..].index(find)
      return value if pos.nil?

      (pos + start.to_i).to_f
    end

    # SEARCH: Returns position of one text string within another
    # (case-insensitive). Unlike FIND, Excel SEARCH supports the wildcards
    # * (any run) and ? (any single character), with ~ escaping them.
    # Same error contract as FIND.
    def self.search(find_text : CellValue, within_text : CellValue, start_num : CellValue = 1.0) : CellValue
      if error = first_error([find_text, within_text, start_num])
        return error
      end
      find = to_string(find_text)
      within = to_string(within_text)
      start = to_float(start_num) || 1.0

      return start.to_f if find.empty?
      return value if start < 1 || start > within.size

      haystack = within[(start.to_i - 1)..].downcase

      if find.includes?('*') || find.includes?('?')
        pattern = wildcard_regex(find)
        return value unless pattern
        pos = haystack.index(pattern)
        return value if pos.nil?
        (pos + start.to_i).to_f
      else
        pos = haystack.index(find.downcase)
        return value if pos.nil?
        (pos + start.to_i).to_f
      end
    end

    # Build a case-insensitive regex from an Excel wildcard pattern:
    # * matches any run of characters, ? a single character, and ~ escapes
    # the next wildcard character. Returns nil for a malformed pattern.
    private def self.wildcard_regex(pattern : String) : Regex?
      io = IO::Memory.new
      escaped = false
      pattern.each_char do |char|
        if escaped
          io << Regex.escape(char.downcase.to_s)
          escaped = false
        elsif char == '~'
          escaped = true
        elsif char == '*'
          io << ".*"
        elsif char == '?'
          io << "."
        else
          io << Regex.escape(char.downcase.to_s)
        end
      end
      return if escaped # dangling ~ escapes nothing
      Regex.new(io.to_s, Regex::Options::IGNORE_CASE)
    end

    # SUBSTITUTE: Replaces existing text with new text
    def self.substitute(text : CellValue, old_text : CellValue, new_text : CellValue, instance_num : CellValue? = nil) : CellValue
      if error = first_error([text, old_text, new_text])
        return error
      end
      txt = to_string(text)
      old = to_string(old_text)
      new = to_string(new_text)

      return txt if old.empty?

      if instance_num
        inst = to_float(instance_num)
        return txt if inst.nil? || inst < 1

        # Replace only nth instance
        count = 0
        txt.gsub(old) do |match|
          count += 1
          count == inst.to_i ? new : match
        end
      else
        # Replace all instances
        txt.gsub(old, new)
      end
    end

    # TEXT: Formats a number and converts to text
    def self.text_func(value : CellValue, format_text : CellValue) : CellValue
      num = to_float(value)
      fmt = to_string(format_text)

      return to_string(value) if num.nil?

      # Basic format codes support
      case fmt
      when /^0+$/, /^0+\.0+$/
        # Decimal format: Excel keeps the format's width ("0.00" of 2.5 is
        # "2.50"), but a whole-number format ("0") shows no decimal part.
        decimal_places = fmt.count('0') - (fmt.index('.') || fmt.size)
        rounded = excel_round(num, decimal_places)
        decimal_places > 0 ? sprintf("%.#{decimal_places}f", rounded) : whole_or_string(rounded)
      when /#,##0/
        # Thousands separator (whole-number format)
        whole_or_string(num).reverse.gsub(/(\d{3})(?=\d)/, "\\1,").reverse
      when /^%$/
        "#{(num * 100).round(0).to_i}%"
      else
        # Default to number string
        num.to_s
      end
    end

    # VALUE: Converts text to number. Excel parses the whole string (with
    # optional thousands commas, exponent, and a trailing percent sign) and
    # rejects anything with trailing garbage — unlike a lenient
    # leading-number parse, where VALUE("5abc") would give 5.
    def self.value_func(text : CellValue) : CellValue
      if error = first_error([text])
        return error
      end
      txt = to_string(text).strip

      number_part = txt.rchop("%")
      is_percent = number_part.size != txt.size

      unless number_part.matches?(/\A[+-]?(\d{1,3}(,\d{3})+|\d+)?(\.\d*)?([eE][+-]?\d+)?\z/) &&
             number_part.matches?(/\A[+-]?(.*\d|\.?\d)\z/)
        return value
      end

      begin
        num = BigFloat.new(number_part.delete(','))
        is_percent ? num / 100 : num
      rescue
        value
      end
    end

    # PROPER: Capitalizes the first letter of every word. Excel treats any
    # non-letter as a word boundary, so "o'brien" becomes "O'Brien".
    def self.proper(text : CellValue) : CellValue
      if error = first_error([text])
        return error
      end
      txt = to_string(text)
      return "" if txt.empty?

      capitalize_next = true
      txt.chars.map do |char|
        result = if capitalize_next && char.letter?
                   char.upcase
                 else
                   char.downcase
                 end
        capitalize_next = !char.letter?
        result
      end.join
    end

    # CLEAN: Removes non-printable characters. Excel removes all ASCII
    # control characters 0-31, including tabs, newlines and carriage returns.
    def self.clean(text : CellValue) : CellValue
      if error = first_error([text])
        return error
      end
      to_string(text).gsub(/[\x00-\x1F]/, "")
    end

    # EXACT: Compares two text strings (case-sensitive)
    def self.exact(text1 : CellValue, text2 : CellValue) : CellValue
      if error = first_error([text1, text2])
        return error
      end
      to_string(text1) == to_string(text2)
    end

    # REPT: Repeats text given number of times. A non-numeric count is
    # #VALUE!, not a blank.
    def self.rept(text : CellValue, number_times : CellValue) : CellValue
      if error = first_error([text, number_times])
        return error
      end
      txt = to_string(text)
      num = to_float(number_times)
      return value if num.nil?
      return value if num < 0

      txt * num.to_i
    end

    # Date and time functions

    # TODAY: Returns current date as serial number
    def self.today : CellValue
      # Excel date system: days since January 1, 1900
      epoch = Time.utc(1900, 1, 1)
      seconds = (Time.utc - epoch).total_seconds.to_i64
      days = (seconds // 86400).to_i
      (days + 2).to_f # Excel's 1900 date system has a bug treating 1900 as leap year
    end

    # NOW: Returns current date and time as serial number
    def self.now : CellValue
      # Excel datetime: fractional part represents time
      epoch = Time.utc(1900, 1, 1)
      seconds = (Time.utc - epoch).total_seconds.to_i64
      days = (seconds // 86400).to_i
      # Add fractional time component
      seconds_today = Time.utc.hour * 3600 + Time.utc.minute * 60 + Time.utc.second
      fractional = seconds_today / 86400.0

      (days + 2).to_f + fractional
    end

    # YEAR: Extracts year from date serial number
    def self.year(serial_number : CellValue) : CellValue
      if error = first_error([serial_number])
        return error
      end
      num = to_float(serial_number)
      return value if num.nil?

      epoch = Time.utc(1900, 1, 1)
      date = epoch + Time::Span.new(seconds: (num.to_i64 - 2) * 86400)
      date.year.to_f
    end

    # MONTH: Extracts month from date serial number
    def self.month(serial_number : CellValue) : CellValue
      if error = first_error([serial_number])
        return error
      end
      num = to_float(serial_number)
      return value if num.nil?

      epoch = Time.utc(1900, 1, 1)
      date = epoch + Time::Span.new(seconds: (num.to_i64 - 2) * 86400)
      date.month.to_f
    end

    # DAY: Extracts day from date serial number
    def self.day(serial_number : CellValue) : CellValue
      if error = first_error([serial_number])
        return error
      end
      num = to_float(serial_number)
      return value if num.nil?

      epoch = Time.utc(1900, 1, 1)
      date = epoch + Time::Span.new(seconds: (num.to_i64 - 2) * 86400)
      date.day.to_f
    end

    # DATEDIF: Calculates difference between two dates. The truncated
    # units (YM, MD, YD) follow Excel's borrowing algorithms: YM adjusts
    # for the day of month, MD borrows days from end's previous month
    # (which Excel lets go negative), and YD anchors start's month/day in
    # the year of end.
    def self.datedif(start_date : CellValue, end_date : CellValue, unit : CellValue) : CellValue
      if error = first_error([start_date, end_date, unit])
        return error
      end
      start = to_float(start_date)
      end_d = to_float(end_date)
      u = to_string(unit)

      return value if start.nil? || end_d.nil?

      start_epoch = Time.utc(1900, 1, 1) + Time::Span.new(seconds: (start.to_i64 - 2) * 86400)
      end_epoch = Time.utc(1900, 1, 1) + Time::Span.new(seconds: (end_d.to_i64 - 2) * 86400)

      case u.upcase
      when "Y"
        years = end_epoch.year - start_epoch.year
        years -= 1 if end_epoch < TimeHelpers.add_years(start_epoch, years.to_i)
        years.to_f
      when "M"
        months = (end_epoch.year - start_epoch.year) * 12 + (end_epoch.month - start_epoch.month)
        months -= 1 if end_epoch < TimeHelpers.add_months(start_epoch, months.to_i)
        months.to_f
      when "D"
        # Excel returns #NUM! when the end precedes the start.
        return num if end_d < start
        (end_d - start).to_f
      when "MD"
        # Days ignoring months and years: borrow from the month before
        # end's when end's day hasn't reached start's day yet.
        day_diff = end_epoch.day - start_epoch.day
        if day_diff < 0
          prev_month = TimeHelpers.add_months(Time.utc(end_epoch.year, end_epoch.month, 1), -1)
          day_diff += utc_days_in_month(prev_month.year, prev_month.month)
        end
        day_diff.to_f
      when "YM"
        # Months ignoring years, still accounting for the day of month.
        month_diff = end_epoch.month - start_epoch.month
        month_diff -= 1 if end_epoch.day < start_epoch.day
        month_diff %= 12
        month_diff.to_f
      when "YD"
        # Days ignoring years: anchor start's month/day in end's year.
        anchor_day = Math.min(start_epoch.day, utc_days_in_month(end_epoch.year, start_epoch.month))
        anchor = Time.utc(end_epoch.year, start_epoch.month, anchor_day)
        if anchor > end_epoch
          prev_year = end_epoch.year - 1
          anchor_day = Math.min(start_epoch.day, utc_days_in_month(prev_year, start_epoch.month))
          anchor = Time.utc(prev_year, start_epoch.month, anchor_day)
        end
        ((end_epoch - anchor).total_seconds.to_i64 // 86400).to_f
      else
        value
      end
    end

    # DATE: Returns the Excel date serial for year/month/day. Out-of-range
    # months roll over (DATE(2020,14,1) is Feb 2021) and day 0 is the last
    # day of the previous month, like Excel.
    def self.date_func(year : CellValue, month : CellValue, day : CellValue) : CellValue
      if error = first_error([year, month, day])
        return error
      end
      y = to_float(year)
      m = to_float(month)
      d = to_float(day)
      return value if y.nil? || m.nil? || d.nil?

      total_months = (y.to_i * 12) + (m.to_i - 1)
      base_year = total_months // 12
      base_month = total_months % 12 + 1
      epoch = Time.utc(base_year, base_month, 1) + Time::Span.new(seconds: (d.to_i64 - 1) * 86400)

      seconds = (epoch - Time.utc(1900, 1, 1)).total_seconds.to_i64
      days = (seconds // 86400).to_i
      (days + 2).to_f
    end

    # EOMONTH: Returns last day of month offset from date
    def self.eomonth(start_date : CellValue, months : CellValue = 0.0) : CellValue
      if error = first_error([start_date, months])
        return error
      end
      start = to_float(start_date)
      m = to_float(months) || 0.0
      return value if start.nil?

      epoch = Time.utc(1900, 1, 1) + Time::Span.new(seconds: (start.to_i64 - 2) * 86400)
      target = TimeHelpers.add_months(epoch, m.to_i)

      # Find last day of target month
      last_day = utc_days_in_month(target.year, target.month)
      end_of_month = Time.utc(target.year, target.month, last_day)

      # Convert back to serial number
      seconds = (end_of_month - Time.utc(1900, 1, 1)).total_seconds.to_i64
      days = (seconds // 86400).to_i
      (days + 2).to_f
    end

    # Conditional functions

    # IFS: Evaluates multiple conditions and returns value for first true condition
    def self.ifs(pairs : Array(CellValue)) : CellValue
      # Pairs should be [condition1, value1, condition2, value2, ...]
      return value if pairs.size < 2
      return value if pairs.size.odd?

      pairs.each_slice(2) do |slice|
        # Excel propagates an error in a condition, but not an error sitting
        # in a branch value that is simply never taken.
        if error = first_error([slice[0]])
          return error
        end
        condition = excel_condition(slice[0])
        next if condition.is_a?(ErrorValue)

        if condition
          return slice[1]
        end
      end

      na # No condition was true
    end

    # SWITCH: Evaluates value against list and returns matching result
    def self.switch_func(expression : CellValue, pairs : Array(CellValue), default : CellValue? = nil) : CellValue
      # Pairs should be [value1, result1, value2, result2, ...]
      return expression if pairs.size < 2
      return expression if pairs.size.odd?

      pairs.each_slice(2) do |slice|
        if compare_values(expression, slice[0]) == 0
          return slice[1]
        end
      end

      default || na
    end

    # Conditional aggregation functions

    # COUNTIF: Counts cells meeting condition
    def self.countif(range : Array(CellValue), criteria : CellValue) : CellValue
      count = 0
      criterion = to_string(criteria)

      range.each do |value|
        if matches_criteria?(value, criterion)
          count += 1
        end
      end

      count.to_f
    end

    # SUMIF: Sums cells meeting condition
    def self.sumif(range : Array(CellValue), criteria : CellValue, sum_range : Array(CellValue)? = nil) : CellValue
      sum_range ||= range
      total = 0.0
      criterion = to_string(criteria)

      range.each_with_index do |value, idx|
        next unless idx < sum_range.size
        next unless matches_criteria?(value, criterion)
        summed = sum_range[idx]
        return summed if summed.is_a?(ErrorValue)
        if num = to_float(summed)
          total += num
        end
      end

      total
    end

    # Helper to check if value matches Excel criteria
    private def self.matches_criteria?(value : CellValue, criterion : String) : Bool
      # Handle operators
      if criterion =~ /^([<>]=?|>=|<=|=|<>)(.*)$/
        operator = $1
        crit_value = $2

        case value
        when BigFloat, Float64, String
          # Try to convert both to numbers for comparison
          val_num = to_float(value)
          crit_num = to_float(crit_value)

          if val_num && crit_num
            case operator
            when ">"  then val_num > crit_num
            when "<"  then val_num < crit_num
            when ">=" then val_num >= crit_num
            when "<=" then val_num <= crit_num
            when "="  then val_num == crit_num
            when "<>" then val_num != crit_num
            else           false
            end
          else
            # String comparison
            val_str = to_string(value)
            case operator
            when "="  then val_str == crit_value
            when "<>" then val_str != crit_value
            else           false
            end
          end
        else
          false
        end
      else
        # Simple equality or wildcard match. A numeric criterion ("5")
        # matches numeric cells by value, not by display text ("5.0").
        val_num = to_float(value)
        crit_num = to_float(criterion)
        if val_num && crit_num && !criterion.includes?('*') && !criterion.includes?('?')
          return val_num == crit_num
        end

        val_str = to_string(value)

        if criterion.includes?('*') || criterion.includes?('?')
          # Wildcard match
          regex_str = "^#{Regex.escape(criterion).gsub("\\*", ".*").gsub("\\?", ".")}$"
          !(val_str =~ Regex.new(regex_str, Regex::Options::IGNORE_CASE)).nil?
        else
          # Case-insensitive equality
          val_str.downcase == criterion.downcase
        end
      end
    end

    # Lookup functions (basic implementation for single-column lookups)

    # VLOOKUP: Vertical lookup
    def self.vlookup(lookup_value : CellValue, table_array : Array(Array(CellValue)), col_index_num : CellValue, range_lookup : CellValue? = true) : CellValue
      col_idx = to_float(col_index_num)
      return value if col_idx.nil? || col_idx < 1

      exact_match = range_lookup == false || to_bool(range_lookup) == false

      # No explicit type annotation: generated programs call this with
      # Array(String) tables (fetch_cell_range results), and the compiler
      # instantiates this method per call site, so a pinned annotation
      # wouldn't type-check for those instantiations.
      candidate = nil
      table_array.each do |row|
        next if row.empty?

        compare_result = compare_values(lookup_value, row[0])
        next if compare_result.nil?

        if exact_match
          if compare_result == 0
            candidate = row
            break
          end
        elsif compare_result >= 0
          # Approximate match: the table's first column is sorted ascending,
          # so the answer is the LAST value <= the lookup value.
          candidate = row
        end
      end

      return na if candidate.nil?

      col = col_idx.to_i - 1
      return ref if col >= candidate.size
      blank_as_zero(candidate[col])
    end

    # HLOOKUP: Horizontal lookup
    def self.hlookup(lookup_value : CellValue, table_array : Array(Array(CellValue)), row_index_num : CellValue, range_lookup : CellValue? = true) : CellValue
      row_idx = to_float(row_index_num)
      return value if row_idx.nil? || row_idx < 1

      exact_match = range_lookup == false || to_bool(range_lookup) == false

      if table_array.empty? || table_array[0].empty?
        return value
      end

      first_row = table_array[0]

      # Find matching column in first row: exact match, or (approximate
      # mode, sorted ascending) the LAST value <= the lookup value.
      match_col = -1

      first_row.each_with_index do |cell, col|
        compare_result = compare_values(lookup_value, cell)
        next if compare_result.nil?

        if exact_match
          if compare_result == 0
            match_col = col
            break
          end
        elsif compare_result >= 0
          match_col = col
        end
      end

      return na if match_col == -1

      # Return value from specified row
      target_row = row_idx.to_i - 1
      return ref if target_row >= table_array.size

      blank_as_zero(table_array[target_row][match_col]?)
    end

    # INDEX: Returns value from array at given position
    def self.index_func(array : Array(Array(CellValue)), row_num : CellValue, column_num : CellValue = 1.0) : CellValue
      row = to_float(row_num)
      col = to_float(column_num)
      return value if row.nil? || col.nil? || row < 1 || col < 1

      target_row = row.to_i - 1
      target_col = col.to_i - 1

      return ref if target_row >= array.size
      return ref if target_col >= array[target_row].size

      blank_as_zero(array[target_row][target_col]? || ref)
    end
  end
end
