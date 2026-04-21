require_relative 'test_helper'

class MetaRangeTest < Minitest::Test

  def make_range(sheet_name, columns, rows_data)
    sheet = StubRowSheet.new(sheet_name)
    columns.each { |c| sheet.add_column(c) }
    range = WinExcelDb::MetaRange.new
    rows_data.each do |values|
      data_row = sheet.add_stub_row(values)
      range.push(WinExcelDb::MetaRow.new(data_row))
    end
    range
  end

  # --- leftjoin! 3-argument (1 key) ---

  def test_leftjoin_bang_3arg_matches
    orders = make_range('Orders',
      ['OrderID', 'ProductID'],
      [{'OrderID' => 'O1', 'ProductID' => 'P1'},
       {'OrderID' => 'O2', 'ProductID' => 'P2'}])

    products = make_range('Products',
      ['ProductID', 'Name'],
      [{'ProductID' => 'P1', 'Name' => 'Apple'},
       {'ProductID' => 'P2', 'Name' => 'Banana'}])

    orders.leftjoin!('Orders.ProductID', products, 'Products.ProductID')

    result = []
    orders.each { |r| result << r.read('Products.Name') }
    assert_equal ['Apple', 'Banana'], result
  end

  def test_leftjoin_bang_3arg_no_match_returns_empty_string
    orders = make_range('Orders',
      ['OrderID', 'ProductID'],
      [{'OrderID' => 'O1', 'ProductID' => 'UNKNOWN'}])

    products = make_range('Products',
      ['ProductID', 'Name'],
      [{'ProductID' => 'P1', 'Name' => 'Apple'}])

    orders.leftjoin!('Orders.ProductID', products, 'Products.ProductID')

    orders.each { |r| assert_equal '', r.read('Products.Name') }
  end

  def test_leftjoin_bang_3arg_keeps_all_rows_left
    orders = make_range('Orders',
      ['OrderID', 'ProductID'],
      [{'OrderID' => 'O1', 'ProductID' => 'P1'},
       {'OrderID' => 'O2', 'ProductID' => 'MISSING'}])

    products = make_range('Products',
      ['ProductID', 'Name'],
      [{'ProductID' => 'P1', 'Name' => 'Apple'}])

    orders.leftjoin!('Orders.ProductID', products, 'Products.ProductID')

    assert_equal 2, orders.length
  end

  # --- leftjoin! 5-argument (2 keys) ---

  def test_leftjoin_bang_5arg_both_keys_must_match
    left = make_range('Left',
      ['UserID', 'JourneyID', 'Val'],
      [{'UserID' => 'U1', 'JourneyID' => 'J1', 'Val' => 'match'},
       {'UserID' => 'U1', 'JourneyID' => 'J2', 'Val' => 'no_match'}])

    right = make_range('Right',
      ['UserID', 'JourneyID', 'Info'],
      [{'UserID' => 'U1', 'JourneyID' => 'J1', 'Info' => 'found'}])

    left.leftjoin!('Left.UserID', 'Left.JourneyID', right, 'Right.UserID', 'Right.JourneyID')

    results = []
    left.each { |r| results << r.read('Right.Info') }
    assert_equal ['found', ''], results
  end

  # --- innerjoin! 3-argument ---

  def test_innerjoin_bang_3arg_removes_unmatched
    orders = make_range('Orders',
      ['OrderID', 'CustID'],
      [{'OrderID' => 'O1', 'CustID' => 'C1'},
       {'OrderID' => 'O2', 'CustID' => 'MISSING'},
       {'OrderID' => 'O3', 'CustID' => 'C2'}])

    customers = make_range('Customers',
      ['CustID', 'Name'],
      [{'CustID' => 'C1', 'Name' => 'Alice'},
       {'CustID' => 'C2', 'Name' => 'Bob'}])

    orders.innerjoin!('Orders.CustID', customers, 'Customers.CustID')

    assert_equal 2, orders.length
    names = []
    orders.each { |r| names << r.read('Customers.Name') }
    assert_equal ['Alice', 'Bob'], names
  end

  def test_innerjoin_bang_3arg_empty_when_no_match
    left  = make_range('L', ['ID'], [{'ID' => 'X'}])
    right = make_range('R', ['ID'], [{'ID' => 'Y'}])
    left.innerjoin!('L.ID', right, 'R.ID')
    assert_equal 0, left.length
  end

  # --- innerjoin! 5-argument ---

  def test_innerjoin_bang_5arg_composite_key
    left = make_range('L',
      ['A', 'B'],
      [{'A' => '1', 'B' => 'x'},
       {'A' => '1', 'B' => 'y'},
       {'A' => '2', 'B' => 'x'}])

    right = make_range('R',
      ['A', 'B', 'Info'],
      [{'A' => '1', 'B' => 'x', 'Info' => 'hit'}])

    left.innerjoin!('L.A', 'L.B', right, 'R.A', 'R.B')

    assert_equal 1, left.length
    left.each { |r| assert_equal 'hit', r.read('R.Info') }
  end

  def test_leftjoin_bang_3arg_with_empty_joining_range
    orders = make_range('Orders', ['OrderID'], [{'OrderID' => 'O1'}])
    empty_range = WinExcelDb::MetaRange.new
    orders.leftjoin!('Orders.OrderID', empty_range, 'Products.ProductID')
    assert_equal 1, orders.length  # left join keeps all rows
    orders.each { |r| assert_equal '', r.read('Products.ProductID') }
  end

  # --- non-bang variants return new range ---

  def test_leftjoin_non_bang_does_not_modify_original
    orders = make_range('Orders',
      ['OrderID', 'ProductID'],
      [{'OrderID' => 'O1', 'ProductID' => 'P1'}])

    products = make_range('Products',
      ['ProductID', 'Name'],
      [{'ProductID' => 'P1', 'Name' => 'Apple'}])

    new_range = orders.leftjoin('Orders.ProductID', products, 'Products.ProductID')

    assert_equal 1, new_range.length
    assert_equal 1, orders.length  # original unchanged in size
  end

  def test_innerjoin_non_bang_returns_new_range
    left  = make_range('L', ['ID'], [{'ID' => 'X'}, {'ID' => 'Y'}])
    right = make_range('R', ['ID'], [{'ID' => 'X'}])

    new_range = left.innerjoin('L.ID', right, 'R.ID')

    assert_equal 1, new_range.length
    assert_equal 2, left.length  # original unchanged
  end

  # --- selection! ---

  def test_selection_bang_string_match
    range = make_range('Items',
      ['ID', 'Color'],
      [{'ID' => '1', 'Color' => 'red'},
       {'ID' => '2', 'Color' => 'blue'},
       {'ID' => '3', 'Color' => 'red'}])

    range.selection!('Items.Color', 'red')
    assert_equal 2, range.length
  end

  def test_selection_bang_regex
    range = make_range('Items',
      ['ID'],
      [{'ID' => 'E001'}, {'ID' => 'X999'}, {'ID' => 'E002'}])

    range.selection!('Items.ID', /^E\d{3}$/)
    assert_equal 2, range.length
  end

  def test_selection_bang_block
    range = make_range('Items',
      ['Val'],
      [{'Val' => '10'}, {'Val' => '20'}, {'Val' => '5'}])

    range.selection! { |r| r.read('Items.Val').to_i > 9 }
    assert_equal 2, range.length
  end

  def test_selection_non_bang_returns_new_range
    range = make_range('Items',
      ['Color'],
      [{'Color' => 'red'}, {'Color' => 'blue'}])

    new_range = range.selection('Items.Color', 'red')
    assert_equal 1, new_range.length
    assert_equal 2, range.length  # original unchanged
  end

  def test_selection_non_bang_block
    range = make_range('Items',
      ['Val'],
      [{'Val' => '1'}, {'Val' => '2'}, {'Val' => '3'}])

    new_range = range.selection { |r| r.read('Items.Val').to_i >= 2 }
    assert_equal 2, new_range.length
    assert_equal 3, range.length
  end

  # --- sort, take ---

  def test_sort_by
    range = make_range('Items',
      ['N'],
      [{'N' => '3'}, {'N' => '1'}, {'N' => '2'}])

    range.sort_by! { |r| r.read('Items.N').to_i }
    vals = []
    range.each { |r| vals << r.read('Items.N').to_i }
    assert_equal [1, 2, 3], vals
  end

  def test_take
    range = make_range('Items',
      ['N'],
      [{'N' => 'a'}, {'N' => 'b'}, {'N' => 'c'}])

    new_range = range.take(2)
    assert_equal 2, new_range.length
    assert_equal 3, range.length
  end

end
