# Example 03: Buffered writes vs. cell-by-cell writes
#
# Shows: buffered_mode=true, commit_buffer, timing comparison
#
# Run: ruby 03_commit_buffer.rb

require_relative '../lib/win_excel_db'
require 'win32ole'

TMP   = File.join(__dir__, 'tmp')
FILE1 = File.join(TMP, 'example03_cellbycell.xlsx')
FILE2 = File.join(TMP, 'example03_buffered.xlsx')
ROWS  = 100

def make_blank_xlsx(path)
  excel = WIN32OLE.new('Excel.Application')
  excel.DisplayAlerts = false
  excel.Visible = false
  wb = excel.Workbooks.Add
  wb.SaveAs(path.gsub('/', '\\'))
  wb.Close
  excel.Quit
end

make_blank_xlsx(FILE1)
make_blank_xlsx(FILE2)

# --- cell-by-cell ---

db1 = WinExcelDb::Handler.new(FILE1.gsub('/', '\\'))
db1.interactive(false)
sheet1 = db1.create_row_sheet('Data', ['ID', 'Value', 'Label'])

t1 = Time.now
ROWS.times do |i|
  row = sheet1.create_meta_row
  row.write('Data.ID',    "R#{i+1}")
  row.write('Data.Value', i * 1.5)
  row.write('Data.Label', "item_#{i+1}")
end
elapsed1 = Time.now - t1

db1.save
db1.close
puts "Cell-by-cell  (#{ROWS} rows): #{elapsed1.round(2)}s"

# --- buffered ---

db2 = WinExcelDb::Handler.new(FILE2.gsub('/', '\\'))
db2.interactive(false)
sheet2 = db2.create_row_sheet('Data', ['ID', 'Value', 'Label'])

# Pre-create all rows (no Excel calls yet)
rows = ROWS.times.map { sheet2.create_meta_row }

t2 = Time.now
sheet2.buffered_mode = true
rows.each_with_index do |row, i|
  row.write('Data.ID',    "R#{i+1}")
  row.write('Data.Value', i * 1.5)
  row.write('Data.Label', "item_#{i+1}")
end
sheet2.commit_buffer        # single Excel range write
sheet2.buffered_mode = false
elapsed2 = Time.now - t2

db2.save
db2.close
puts "Buffered      (#{ROWS} rows): #{elapsed2.round(2)}s"
puts "Factor: #{(elapsed1 / elapsed2).round(1)}x faster with buffer"
puts "\nDone."
