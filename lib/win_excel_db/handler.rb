require 'win32ole'
require_relative 'row_sheet'

module WinExcelDb
  class Handler

    def initialize(path)
      @path = path
      @excel = WIN32OLE.new('Excel.Application')
      @excel.DisplayAlerts = false
      @excel.Visible = true
      @workbook = @excel.Workbooks.Open(@path)
    end


    def get_row_sheet(sheet_name)
      worksheet = @workbook.Worksheets(sheet_name)
      worksheet.Activate # only for active sheet Filtermode is evaluated correctly
      worksheet.ShowAllData if (worksheet.FilterMode || worksheet.AutoFilterMode)

      return RowSheet.new(worksheet, self)
    end

    def create_row_sheet(sheet_name, headers)
      worksheet = @workbook.Worksheets.Add
      worksheet.ShowAllData if worksheet.FilterMode
      worksheet.Name=sheet_name
      count=@workbook.Worksheets.Count
      worksheet.Move(nil, @workbook.Worksheets(count))
      headers.uniq! #deletes duplicated entries in headersarray
      headers.each_with_index do |header, n|
        worksheet.Cells(1, n+1).Value=header
      end
      return RowSheet.new(worksheet, self)
    end


    def close
      @workbook.Saved = true
      @workbook.Close
      @excel.Quit
    end

    def save_as(path)
      @workbook.SaveAs(path)
    end

    def save
      @workbook.Save
    end

    def interactive(bool)
      @excel.Interactive = bool
      @excel.ScreenUpdating = bool
    end

    # Kills orphaned Excel automation processes left over from previous runs.
    # Uses WMI to find excel.exe instances started with the /automation flag.
    def self.kill_orphaned_instances
      wmi = WIN32OLE.connect('winmgmts://')
      processes = wmi.ExecQuery("select * from win32_process where commandline like '%excel.exe\"% /automation %'")
      processes.each do |process|
        Process.kill('KILL', process.ProcessID)
      end
    end

  end
end
