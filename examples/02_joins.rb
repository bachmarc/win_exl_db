# Example 02: Joins across two sheets
#
# Shows: leftjoin! (1-key), innerjoin! (2-key), selection!, cross-sheet field access
#
# Data model:
#   Orders  — OrderID, CustomerID, ProductID, Qty
#   Products — ProductID, Name, Price
#   Customers — CustomerID, Region, Name
#
# Run: ruby 02_joins.rb

require_relative '../lib/win_excel_db'
require 'win32ole'

TMP  = File.join(__dir__, 'tmp')
FILE = File.join(TMP, 'example02.xlsx')

# --- setup: create file with 3 sheets ---

excel = WIN32OLE.new('Excel.Application')
excel.DisplayAlerts = false
excel.Visible = false
wb = excel.Workbooks.Add
wb.SaveAs(FILE.gsub('/', '\\'))
wb.Close
excel.Quit

db = WinExcelDb::Handler.new(FILE.gsub('/', '\\'))
db.interactive(false)

# Products sheet
products = db.create_row_sheet('Products', ['ProductID', 'Name', 'Price'])
[['PR01', 'Apple',  0.99],
 ['PR02', 'Banana', 0.49],
 ['PR03', 'Cherry', 2.99]].each do |id, name, price|
  r = products.create_meta_row
  r.write('Products.ProductID', id)
  r.write('Products.Name',      name)
  r.write('Products.Price',     price)
end

# Customers sheet
customers = db.create_row_sheet('Customers', ['CustomerID', 'Region', 'Name'])
[['C01', 'EMEA', 'Alice'],
 ['C02', 'NA',   'Bob'],
 ['C03', 'EMEA', 'Carol']].each do |id, region, name|
  r = customers.create_meta_row
  r.write('Customers.CustomerID', id)
  r.write('Customers.Region',     region)
  r.write('Customers.Name',       name)
end

# Orders sheet
orders = db.create_row_sheet('Orders', ['OrderID', 'CustomerID', 'ProductID', 'Qty'])
[['O001', 'C01', 'PR01', 10],
 ['O002', 'C02', 'PR03',  5],
 ['O003', 'C01', 'PR02', 20],
 ['O004', 'C03', 'PR01',  3]].each do |oid, cid, pid, qty|
  r = orders.create_meta_row
  r.write('Orders.OrderID',    oid)
  r.write('Orders.CustomerID', cid)
  r.write('Orders.ProductID',  pid)
  r.write('Orders.Qty',        qty)
end

db.save
db.close

# --- query ---

db2 = WinExcelDb::Handler.new(FILE.gsub('/', '\\'))
db2.interactive(false)

order_range    = db2.get_row_sheet('Orders').meta_range
product_range  = db2.get_row_sheet('Products').meta_range
customer_range = db2.get_row_sheet('Customers').meta_range

# leftjoin!: enrich orders with product name/price (1-key match)
order_range.leftjoin!('Orders.ProductID', product_range, 'Products.ProductID')

# leftjoin!: enrich with customer info
order_range.leftjoin!('Orders.CustomerID', customer_range, 'Customers.CustomerID')

puts "All orders with product and customer info:"
order_range.each do |row|
  puts "  #{row.read('Orders.OrderID')}  " \
       "#{row.read('Customers.Name')} (#{row.read('Customers.Region')})  " \
       "#{row.read('Products.Name')} x#{row.read('Orders.Qty').to_i}  " \
       "= #{(row.read('Products.Price').to_f * row.read('Orders.Qty').to_i).round(2)}"
end

# selection!: only EMEA customers
order_range.selection!('Customers.Region', 'EMEA')
puts "\nEMEA orders only (#{order_range.length}):"
order_range.each do |row|
  puts "  #{row.read('Orders.OrderID')}  #{row.read('Customers.Name')}"
end

# innerjoin! example: rebuild and keep only orders where customer exists (inner = no unmatched)
order_range2 = db2.get_row_sheet('Orders').meta_range
order_range2.innerjoin!('Orders.CustomerID', customer_range, 'Customers.CustomerID')
puts "\nInnerjoin result (#{order_range2.length} orders matched to a customer):"
order_range2.each do |row|
  puts "  #{row.read('Orders.OrderID')}  #{row.read('Customers.Name')}"
end

db2.close
puts "\nDone."
