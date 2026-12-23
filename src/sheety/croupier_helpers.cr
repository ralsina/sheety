require "big"
require "./cell_refs"

module Sheety
  # Helper functions for generated spreadsheet binaries
  #
  # These are included in the generated Crystal code to provide
  # efficient cell value fetching operations.
  module CroupierHelpers
    # Fetch a single cell value. The k/v store holds display text, so a
    # stored Excel error code ("#DIV/0!", ...) is converted back into a
    # typed ErrorValue here — the one place raw cells enter formula
    # evaluation. That makes error propagation Excel-faithful downstream:
    # referencing an errored cell yields the error, not its text.
    def fetch_cell(cell_ref : String) : Sheety::Functions::CellValue
      raw = Croupier::TaskManager.get(cell_ref) || ""
      if code = ExcelError.from_code?(raw)
        Sheety::Functions::ErrorValue.new(code)
      else
        raw
      end
    end

    # The k/v store key for a cell. Sheet-less spreadsheets (the
    # add_formula path without a sheet) key cells bare ("A1"); sheeted
    # ones prefix the sheet ("Sheet1!A1"), exactly like the bare
    # fetch_cell calls the generator emits for sheet-less CellRefs.
    private def cell_key(sheet : String?, col : String, row : Int32) : String
      sheet ? "#{sheet}!#{col}#{row}" : "#{col}#{row}"
    end

    # Fetch a range of cells (e.g., "Sheet1!A1:A100") as a flat,
    # row-major array of values.
    def fetch_cell_range(sheet : String?, start_col : String, start_row : Int32, end_col : String, end_row : Int32) : Array(Sheety::Functions::CellValue)
      start_col_num = CellRefs.col_to_num(start_col)
      end_col_num = CellRefs.col_to_num(end_col)

      # Build array of cell references and fetch values
      result = [] of Sheety::Functions::CellValue
      (start_row..end_row).each do |row|
        (start_col_num..end_col_num).each do |col|
          col_str = CellRefs.num_to_col(col)
          result << fetch_cell(cell_key(sheet, col_str, row))
        end
      end
      result
    end

    # Fetch a range of cells as a 2D table (one Array of values per row),
    # for functions that take a table argument (VLOOKUP, HLOOKUP, INDEX).
    # Takes the same arguments as fetch_cell_range so the generator treats
    # both helpers uniformly.
    def fetch_cell_range_2d(sheet : String?, start_col : String, start_row : Int32, end_col : String, end_row : Int32) : Array(Array(Sheety::Functions::CellValue))
      start_col_num = CellRefs.col_to_num(start_col)
      end_col_num = CellRefs.col_to_num(end_col)

      result = [] of Array(Sheety::Functions::CellValue)
      (start_row..end_row).each do |row|
        current_row = [] of Sheety::Functions::CellValue
        (start_col_num..end_col_num).each do |col|
          col_str = CellRefs.num_to_col(col)
          current_row << fetch_cell(cell_key(sheet, col_str, row))
        end
        result << current_row
      end
      result
    end

    # Generate k/v store input keys for a range
    def range_inputs(sheet : String?, start_col : String, start_row : Int32, end_col : String, end_row : Int32) : Array(String)
      start_col_num = CellRefs.col_to_num(start_col)
      end_col_num = CellRefs.col_to_num(end_col)

      # Build array of k/v store keys
      result = [] of String
      (start_row..end_row).each do |row|
        (start_col_num..end_col_num).each do |col|
          col_str = CellRefs.num_to_col(col)
          result << "kv://" + cell_key(sheet, col_str, row)
        end
      end
      result
    end

    # Convert task result to string for k/v store output. Error outcomes
    # stay typed (Functions::ErrorValue for Excel-domain errors,
    # Functions::RuntimeErrorValue for crashed formulas) all the way to
    # this single choke point.
    def format_result(result) : String
      case result
      when BigFloat
        # Whole numbers display without a decimal part ("10", not "10.0").
        # Overflow-safe: BigFloat#to_i raises past Int32, so compare
        # against #floor and emit via BigInt.
        if result.finite? && result == result.floor
          result.to_big_i.to_s
        else
          result.to_s
        end
      when Float64
        # Same normalization as BigFloat: many functions return Float64
        # (Math.sqrt, FIND's positions, ...), and Excel shows 2, not 2.0.
        big = BigFloat.new(result)
        if big.finite? && big == big.floor
          big.to_big_i.to_s
        else
          result.to_s
        end
      when String
        result
      when Bool
        result ? "TRUE" : "FALSE"
      when Sheety::Functions::ErrorValue
        result.to_s
      when Sheety::Functions::RuntimeErrorValue
        result.to_s
      when Nil
        ""
      else
        result.to_s
      end
    end

    # Excel propagates an error operand through arithmetic: =A1+1 with A1
    # showing #DIV/0! yields #DIV/0!, not a blank or the other operand.
    # Every binary/unary helper starts with this check.
    private def propagate_operand_error(left, right = nil) : Sheety::Functions::ErrorValue?
      if left.is_a?(Sheety::Functions::ErrorValue)
        return left
      elsif right.is_a?(Sheety::Functions::ErrorValue)
        return right
      end
      nil
    end

    # Helper for binary arithmetic operations. Results stay typed until
    # the task body's final format_result: an error operand propagates as
    # a real ErrorValue (so IFERROR can catch it mid-expression), and a
    # non-numeric operand yields #VALUE! like Excel ("abc"+1) instead of
    # masking to a blank.
    def bin_add(left, right) : Sheety::Functions::CellValue
      if error = propagate_operand_error(left, right)
        return error
      end
      ln = Sheety::Functions.to_float(left)
      rn = Sheety::Functions.to_float(right)
      return Sheety::Functions.value unless ln && rn
      format_result(ln + rn)
    end

    def bin_sub(left, right) : Sheety::Functions::CellValue
      if error = propagate_operand_error(left, right)
        return error
      end
      ln = Sheety::Functions.to_float(left)
      rn = Sheety::Functions.to_float(right)
      return Sheety::Functions.value unless ln && rn
      format_result(ln - rn)
    end

    def bin_mul(left, right) : Sheety::Functions::CellValue
      if error = propagate_operand_error(left, right)
        return error
      end
      ln = Sheety::Functions.to_float(left)
      rn = Sheety::Functions.to_float(right)
      return Sheety::Functions.value unless ln && rn
      format_result(ln * rn)
    end

    def bin_div(left, right) : Sheety::Functions::CellValue
      if error = propagate_operand_error(left, right)
        return error
      end
      ln = Sheety::Functions.to_float(left)
      rn = Sheety::Functions.to_float(right)
      return Sheety::Functions.value unless ln && rn
      # BigFloat division by zero raises; Excel shows #DIV/0!.
      return Sheety::Functions.div0 if rn == 0
      format_result(ln / rn)
    end

    def bin_pow(left, right) : Sheety::Functions::CellValue
      if error = propagate_operand_error(left, right)
        return error
      end
      ln = Sheety::Functions.to_float(left)
      rn = Sheety::Functions.to_float(right)
      return Sheety::Functions.value unless ln && rn
      # Zero to a negative power raises; Excel shows #DIV/0!.
      return Sheety::Functions.div0 if ln == 0 && rn < 0
      # For integer exponents, use BigFloat's ** operator
      if rn == rn.to_i
        format_result(ln ** rn.to_i)
      else
        # For non-integer exponents, convert to Float and use ** operator
        format_result(BigFloat.new(ln.to_f ** rn.to_f, precision: 64))
      end
    end

    # Unary minus: =-A1. Excel propagates an error operand untouched and
    # shows #VALUE! for non-numeric text.
    def unary_minus(value) : Sheety::Functions::CellValue
      if value.is_a?(Sheety::Functions::ErrorValue)
        return value
      end
      num = Sheety::Functions.to_float(value)
      return Sheety::Functions.value if num.nil?
      format_result(-num)
    end

    # Unary percent: =A1%. Same error semantics as unary minus.
    def unary_percent(value) : Sheety::Functions::CellValue
      if value.is_a?(Sheety::Functions::ErrorValue)
        return value
      end
      num = Sheety::Functions.to_float(value)
      return Sheety::Functions.value if num.nil?
      format_result(num / 100)
    end

    # Initialize multiple cells at once from a hash
    def initialize_cells(cells : Hash(String, String))
      cells.each do |key, value|
        Croupier::TaskManager.set(key, value)
      end
    end

    # Register one formula task. This is a thin wrapper around Croupier::Task.new
    # so that the generated source can register thousands of tasks from a single
    # data-driven loop (one Task.new call site in the compiled program) instead
    # of emitting a literal Task.new block per cell — which made the Crystal
    # compiler run out of memory on large sheets.
    def register_formula_task(id : String, inputs : Array(String), output : String, &block : -> String) : Nil
      Croupier::Task.new(
        id: id,
        inputs: inputs,
        outputs: [output],
      ) do
        block.call
      end
    end

    # Initialize all cells in a range to empty strings
    # This is needed because Croupier requires all input keys to exist
    def initialize_range(sheet : String?, start_col : String, start_row : Int32, end_col : String, end_row : Int32) : Nil
      start_col_num = CellRefs.col_to_num(start_col)
      end_col_num = CellRefs.col_to_num(end_col)

      # Set all cells in range to empty string
      (start_row..end_row).each do |row|
        (start_col_num..end_col_num).each do |col|
          col_str = CellRefs.num_to_col(col)
          Croupier::TaskManager.set(cell_key(sheet, col_str, row), "")
        end
      end
    end
  end
end

# Include the helpers at the top level so they're available in the generated code
include Sheety::CroupierHelpers
