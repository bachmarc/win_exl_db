# Example 04: Deleting rows
#
# Shows: DataRow.delete, safe iteration pattern, known limitations
#
# IMPORTANT: delete_row reindexes all following DataRow objects (O(n)).
# Never delete while iterating directly over @meta_rows — copy to array first.
#
# Run: ruby 04_delete_rows.rb

require_relative '../lib/win_excel_db'
require 'win32ole'

TMP  = File.join(__dir__, 'tmp')
FILE = File.join(TMP, 'example04.xlsx')

excel = WIN32OLE.new('Excel.Application')
excel.DisplayAlerts = false
excel.Visible = false
wb = excel.Workbooks.Add
wb.SaveAs(FILE.gsub('/', '\\'))
wb.Close
excel.Quit

db = WinExcelDb::Handler.new(FILE.gsub('/', '\\'))
db.interactive(false)
sheet = db.create_row_sheet('Items', ['ID', 'Name', 'Keep'])

[['I01', 'Alpha',   'yes'],
 ['I02', 'Beta',    'no'],
 ['I03', 'Gamma',   'yes'],
 ['I04', 'Delta',   'no'],
 ['I05', 'Epsilon', 'yes']].each do |id, name, keep|
  r = sheet.create_meta_row
  r.write('Items.ID',   id)
  r.write('Items.Name', name)
  r.write('Items.Keep', keep)
end

db.save
db.close

# --- reopen and delete rows where Keep == 'no' ---

db2 = WinExcelDb::Handler.new(FILE.gsub('/', '\\'))
db2.interactive(false)
sheet2 = db2.get_row_sheet('Items')
range  = sheet2.meta_range

puts "Before delete (#{range.length} rows):"
range.each { |r| puts "  #{r.read('Items.ID')}  #{r.read('Items.Name')}  keep=#{r.read('Items.Keep')}" }

# Safe pattern: collect rows to delete first, then delete outside the iteration.
# Deleting while iterating meta_rows directly is unsafe because delete_row
# reindexes the underlying data_rows array immediately.
to_delete = []
range.each do |r|
  to_delete << r if r.read('Items.Keep') == 'no'
end

to_delete.each do |r|
  r.delete_row('Items')   # deletes the DataRow from this MetaRow and from the RowSheet
end

db2.save
db2.close

# --- verify ---

db3 = WinExcelDb::Handler.new(FILE.gsub('/', '\\'))
db3.interactive(false)
sheet3 = db3.get_row_sheet('Items')
range3 = sheet3.meta_range

puts "\nAfter delete (#{range3.length} rows):"
range3.each { |r| puts "  #{r.read('Items.ID')}  #{r.read('Items.Name')}" }

db3.close
puts "\nDone."
