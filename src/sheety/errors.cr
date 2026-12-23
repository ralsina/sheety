module Sheety
  # Display text per ExcelError member, indexed by enum value.
  EXCEL_ERROR_TEXTS = ["#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NUM!", "#NAME?", "#N/A"]

  # The closed set of Excel error codes. Shared by the token layer
  # (ErrorToken::XlError) and the value layer (Functions::ErrorValue) so an
  # invalid error code is unrepresentable: text only enters through
  # #from_code?, which raises on anything outside the set.
  enum ExcelError
    Null
    Div0
    Value
    Ref
    Num
    Name
    Na

    # The literal Excel display text ("#DIV/0!").
    def code_text : String
      EXCEL_ERROR_TEXTS[value]
    end

    def to_s(io : IO) : Nil
      io << code_text
    end

    # Parse display text ("#N/A"), nil when it is not a known Excel error.
    def self.from_code?(text : String) : ExcelError?
      case text.upcase
      when "#NULL!"  then Null
      when "#DIV/0!" then Div0
      when "#VALUE!" then Value
      when "#REF!"   then Ref
      when "#NUM!"   then Num
      when "#NAME?"  then Name
      when "#N/A"    then Na
      end
    end
  end

  # Raised when the generated-binary build environment can't be set up
  # (e.g. `shards install` failed in the data directory).
  class SetupError < Exception
  end

  # Base error class for all formula errors
  class FormulaError < Exception
    def initialize(message : String? = nil)
      msg = message || "Not a valid formula"
      super(msg)
    end
  end

  # Raised when a range reference cannot be parsed at all (whole-row
  # ranges like "1:3", malformed bounds). Callers turn this into a loud
  # #VALUE! task rather than computing over an empty cell set.
  class UnsupportedRangeError < FormulaError
    getter range : String

    def initialize(@range : String)
      super("Unsupported range reference: #{@range}")
    end
  end

  # Raised when a range would expand past DependencyExtractor::MAX_RANGE_CELLS.
  class OversizedRangeError < FormulaError
    getter range : String
    getter cells : Int32
    getter limit : Int32

    def initialize(@range : String, @cells : Int32, @limit : Int32)
      super("Range #{@range} expands to #{@cells} cells (limit is #{@limit})")
    end
  end

  # Error raised when an invalid token is encountered
  class TokenError < FormulaError
    def initialize(message = "Invalid string")
      super(message)
    end
  end

  # Error raised when parentheses are mismatched
  class ParenthesesError < FormulaError
    def initialize(message = "Mismatched or misplaced parentheses!")
      super(message)
    end
  end
end
