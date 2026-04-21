# Example 05: Excel instance management
#
# Shows:
#   - Kill orphaned Excel automation processes before starting (WMI query)
#   - Run Excel in background: interactive(false)
#   - Multiple Handler instances open at the same time
#   - Correct close sequence — without close() the Excel process stays in RAM
#
# Run: ruby 05_instance_management.rb

require_relative '../lib/win_excel_db'
require 'win32ole'

TMP   = File.join(__dir__, 'tmp')
FILE1 = File.join(TMP, 'example05a.xlsx')
FILE2 = File.join(TMP, 'example05b.xlsx')

def make_blank_xlsx(path)
  excel = WIN32OLE.new('Excel.Application')
  excel.DisplayAlerts = false
  excel.Visible = false
  wb = excel.Workbooks.Add
  wb.SaveAs(path.gsub('/', '\\'))
  wb.Close
  excel.Quit
end

# --- Step 1: kill any orphaned automation processes from previous runs ---
#
# Excel automation processes are started with the /automation flag.
# They stay in memory if a previous script crashed without calling close().
# WinExcelDb::Handler.kill_orphaned_instances uses WMI to find and kill them.
#
# Safe: only targets excel.exe launched with /automation, not the user's open Excel.

puts "Killing orphaned Excel instances..."
WinExcelDb::Handler.kill_orphaned_instances
puts "Done."

make_blank_xlsx(FILE1)
make_blank_xlsx(FILE2)

# --- Step 2: open two files simultaneously, both in background ---

db1 = WinExcelDb::Handler.new(FILE1.gsub('/', '\\'))
db1.interactive(false)   # hides Excel window, disables screen updates

db2 = WinExcelDb::Handler.new(FILE2.gsub('/', '\\'))
db2.interactive(false)

s1 = db1.create_row_sheet('A', ['Key', 'Val'])
s2 = db2.create_row_sheet('B', ['Key', 'Val'])

r1 = s1.create_meta_row
r1.write('A.Key', 'hello')
r1.write('A.Val', 'world')

r2 = s2.create_meta_row
r2.write('B.Key', 'foo')
r2.write('B.Val', 'bar')

db1.save
db2.save

# --- Step 3: always close — each Handler has its own Excel process ---
#
# WITHOUT close(), the excel.exe process remains running invisibly in the background.
# These orphaned processes accumulate and can be found by kill_orphaned_instances
# on the next run.

db1.close
db2.close

puts "Both files written and closed cleanly."
puts "\nDone."
