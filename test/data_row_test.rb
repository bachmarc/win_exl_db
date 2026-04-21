require_relative 'test_helper'

class DataRowTest < Minitest::Test

  def make_data_row(sheet_name, columns, values_hash)
    sheet = StubRowSheet.new(sheet_name)
    columns.each { |c| sheet.add_column(c) }
    sheet.add_stub_row(values_hash)
  end

  def test_read_returns_value
    dr = make_data_row('Items', ['ID', 'Name'], {'ID' => 'X1', 'Name' => 'Foo'})
    assert_equal 'X1',  dr.read('ID')
    assert_equal 'Foo', dr.read('Name')
  end

  def test_write_updates_value
    dr = make_data_row('Items', ['ID'], {'ID' => 'old'})
    dr.write('ID', 'new')
    assert_equal 'new', dr.read('ID')
  end

  def test_read_missing_field_raises
    dr = make_data_row('Items', ['ID'], {'ID' => 'X1'})
    assert_raises(RuntimeError) { dr.read('NONEXISTENT') }
  end

  def test_write_missing_field_raises
    dr = make_data_row('Items', ['ID'], {'ID' => 'X1'})
    assert_raises(RuntimeError) { dr.write('NONEXISTENT', 'val') }
  end

  def test_delete_removes_from_row_sheet
    dr = make_data_row('Items', ['ID'], {'ID' => 'X1'})
    assert_equal 1, dr.row_sheet.data_rows.length
    dr.delete
    assert_equal 0, dr.row_sheet.data_rows.length
  end

  def test_index_assignment
    dr = make_data_row('Items', ['ID'], {'ID' => 'X1'})
    dr.index = 99
    assert_equal 99, dr.row_number
  end

  def test_name_returns_sheet_name
    dr = make_data_row('MySheet', ['ID'], {'ID' => 'X1'})
    assert_equal 'MySheet', dr.name
  end

end
