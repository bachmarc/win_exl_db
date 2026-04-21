require_relative 'test_helper'

class MetaRowTest < Minitest::Test

  def make_row(sheet_name, values_hash)
    sheet = StubRowSheet.new(sheet_name)
    values_hash.keys.each { |k| sheet.add_column(k) }
    data_row = sheet.add_stub_row(values_hash)
    WinExcelDb::MetaRow.new(data_row)
  end

  def test_read_existing_field
    row = make_row('Events', {'EventID' => 'E001', 'Name' => 'Workshop'})
    assert_equal 'E001',     row.read('Events.EventID')
    assert_equal 'Workshop', row.read('Events.Name')
  end

  def test_read_missing_sheet_returns_empty_string
    row = make_row('Events', {'EventID' => 'E001'})
    assert_equal '', row.read('Programs.ProgramID')
  end

  def test_write_updates_value
    row = make_row('Events', {'EventID' => 'E001'})
    row.write('Events.EventID', 'E999')
    assert_equal 'E999', row.read('Events.EventID')
  end

  def test_write_missing_sheet_raises
    row = make_row('Events', {'EventID' => 'E001'})
    assert_raises(RuntimeError) { row.write('Programs.ProgramID', 'P1') }
  end

  def test_add_second_datarow
    row = make_row('Events', {'EventID' => 'E001'})

    sheet2 = StubRowSheet.new('Programs')
    sheet2.add_column('ProgramID')
    dr2 = sheet2.add_stub_row({'ProgramID' => 'P1'})
    row.add(dr2)

    assert_equal 'E001', row.read('Events.EventID')
    assert_equal 'P1',   row.read('Programs.ProgramID')
  end

  def test_include_returns_truthy_for_present_sheet
    row = make_row('Events', {'EventID' => 'E001'})
    assert row.include?('Events.EventID')
  end

  def test_include_returns_falsy_for_absent_sheet
    row = make_row('Events', {'EventID' => 'E001'})
    refute row.include?('Programs.ProgramID')
  end

  def test_field_parsing_is_cached
    # calling read twice should not break anything (regex result is cached)
    row = make_row('Events', {'EventID' => 'E001'})
    assert_equal 'E001', row.read('Events.EventID')
    assert_equal 'E001', row.read('Events.EventID')
  end

end
