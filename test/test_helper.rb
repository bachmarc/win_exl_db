require 'minitest/autorun'
require_relative '../lib/win_excel_db'

# Minimal stub for RowSheet — avoids needing a real Excel instance
class StubRowSheet
  attr_reader :data_rows, :name

  def initialize(name)
    @name = name
    @data_rows = []
    @header = {}
    @col_counter = 0
  end

  def add_column(name)
    @col_counter += 1
    @header[name] = @col_counter
  end

  def add_stub_row(values_hash)
    row = StubDataRow.new(self, @data_rows.length + 2, @header, values_hash)
    @data_rows << row
    row
  end
end

class StubDataRow
  attr_reader :name, :row_number
  attr_accessor :row_value_array

  def initialize(row_sheet, row_number, header, values_hash)
    @row_sheet = row_sheet
    @row_number = row_number
    @name = row_sheet.name
    @header = header
    @values = values_hash
    @row_value_array = Array.new(WinExcelDb::MAX_COLUMNS)
  end

  def read(field)
    @values[field] || ''
  end

  def write(field, value)
    @values[field] = value
  end

  def index=(i)
    @row_number = i
  end

  def delete
    idx = @row_sheet.data_rows.index(self)
    @row_sheet.data_rows.delete_at(idx) if idx
  end
end
