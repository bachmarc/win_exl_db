module WinExcelDb
  class DataRow
    # Wrapper Class to detach Excel row handling from classes dealing with business content
    # At the end only calling methods of  RowSheet with a fixed line and buffering to avoid slow excelreads

    require_relative 'row_sheet'
    attr_accessor :row_sheet, :row_number, :row_value_array
    attr_reader :name

    def initialize(row_sheet, row_number, header)
      @row_sheet=row_sheet
      @row_number=row_number
      @name=@row_sheet.name
      @header=header
      @row_value_array=Array.new(WinExcelDb::MAX_COLUMNS)
    end

    def read_row_buffer(field)
      if @header[field] then
        position=@header[field] - 1
        @row_value_array[position]
      else
        raise "Trying to read buffered value of not existing Row: #{field} in Worksheet: #{name}"
      end
    end

    def write_row_buffer(field, value)
      raise "Write error! Column #{field} not found in Worksheet #{@name} " if !@header[field]
      position=@header[field] - 1
      @row_value_array[position]=value
    end

    def write(field, value)
      if @row_sheet.data_rows[@row_number-2] == self then
        write_row_buffer(field,value)
        @row_sheet.write(@row_number, field, value)
      else
        raise "Write error! Trying to write #{@name}.#{field} but Data_Row has been deleted in Row_Sheet already"
      end
    end

    def read(field)
      if @row_sheet.data_rows[@row_number-2] == self then
        if read_row_buffer(field) then
          return read_row_buffer(field)
        else
          write_row_buffer(field, @row_sheet.read(@row_number, field))
        end
      else
        raise "Read error! Trying to read #{@name}.#{field} but Data_Row has been deleted in Row_Sheet already"
      end
    end

    def write_formula(field, value)
      if @row_sheet.data_rows[@row_number-2] == self then
        write_row_buffer(field,value)
        @row_sheet.write_formula(@row_number, field, value)
      else
        raise "Write error! Trying to write #{@name}.#{field} but Data_Row has been deleted in Row_Sheet already"
      end
    end

    def read_formula(field)
      if @row_sheet.data_rows[@row_number-2] == self then
        if read_row_buffer(field) then
          return read_row_buffer(field)
        else
          write_row_buffer(field, @row_sheet.read_formula(@row_number, field))
        end
      else
        raise "Read error! Trying to read #{@name}.#{field} but Data_Row has been deleted in Row_Sheet already"
      end
    end

    def index=(index)
      @row_number=index
    end

    def delete
      # delete only if datarow is still known by row_sheet
      if @row_sheet.data_rows[@row_number-2]==self then
        @row_sheet.delete_row(@row_number)
      end
    end

  end
end
