# Example 01: Create a new Excel workbook and write data
#
# Shows: Handler.new (opens/creates), create_row_sheet, MetaRow write, save_as, close
# Then reopens the file and reads back the data to verify the round-trip.
#
# Run: ruby 01_create_and_write.rb

require_relative '../lib/win_excel_db'

TMP = File.join(__dir__, 'tmp')
FILE = File.join(TMP, 'example01.xlsx')

# --- write ---

# Open a blank existing workbook or start from a template.
# For a brand-new file we need an empty xlsx first.
# We create one via Excel itself:
excel = WIN32OLE.new('Excel.Application')
excel.DisplayAlerts = false
excel.Visible = false
wb = excel.Workbooks.Add
wb.SaveAs(FILE.gsub('/', '\\'))
wb.Close
excel.Quit

db = WinExcelDb::Handler.new(FILE.gsub('/', '\\'))
db.interactive(false)

sheet = db.create_row_sheet('Products', ['ID', 'Name', 'Price'])

[['P001', 'Apple',  0.99],
 ['P002', 'Banana', 0.49],
 ['P003', 'Cherry', 2.99]].each do |id, name, price|
  row = sheet.create_meta_row
  row.write('Products.ID',    id)
  row.write('Products.Name',  name)
  row.write('Products.Price', price)
end

db.save
db.close

puts "Written: #{FILE}"

# --- read back ---

db2 = WinExcelDb::Handler.new(FILE.gsub('/', '\\'))
db2.interactive(false)

sheet2 = db2.get_row_sheet('Products')
range  = sheet2.meta_range

puts "\nProducts:"
range.each do |row|
  puts "  #{row.read('Products.ID')}  #{row.read('Products.Name')}  #{row.read('Products.Price')}"
end

db2.close
puts "\nDone."
