require_relative 'data_row'
require_relative 'meta_range'

module WinExcelDb
  class RowSheet

    def initialize(worksheet, excel_handler)
      @deepest_row_index=1 #Adding a row adds 1 later
      @worksheet=worksheet
      @name=@worksheet.Name
      @excel_handler= excel_handler
      get_column_names()
      @data_rows=Array.new
      @buffered_mode=false
      used_range_count=@worksheet.UsedRange.Rows.Count
      (0..used_range_count-2).each_with_index do |counter|
        range_string="A#{counter+2}:#{col_letter(WinExcelDb::MAX_COLUMNS)}#{counter+2}" #one line range starting with 2
        excelrange=@worksheet.Range(range_string)
        value=excelrange.Value
        if !value.empty?&&!array_of_nil?(value[0]) then #row 1 contains headers!
          data_row=DataRow.new(self, counter+2, @header)
          @data_rows[counter]=data_row
          @deepest_row_index=counter+2 # do not use used_range_count because this may include rows behind empty rows
        else
          break
        end
      end
    end

    attr_reader :meta_range, :name, :data_rows

    def empty?
      if @deepest_row_index <= 1 then
        return true
      else
        return false
      end
    end


    def buffered_mode= value
      if value == true
        @buffered_mode = true
        if @deepest_row_index > 2 then
          (0..@deepest_row_index - 2).each_with_index do |counter|
            range_string = "$A$#{counter + 2}:$#{col_letter(WinExcelDb::MAX_COLUMNS)}$#{counter + 2}" #one line range starting with 2
            excelrange = @worksheet.Range(range_string)
            excel_value_array = excelrange.Value
            next if excel_value_array.nil? || excel_value_array[0].nil? # row not yet written to Excel (e.g. after create_meta_row)
            row_value_array = @data_rows[counter].row_value_array
            excel_value_array[0].each_index do |index|
              if !row_value_array[index]
                excel_value_array[0][index] = '' if excel_value_array[0][index] == nil #transfer o
                row_value_array[index] = excel_value_array[0][index]
              end
            end
          end
        end
      elsif value == false
        @buffered_mode = false
      end
    end


    def meta_range
      create_meta_range
    end

    #limited to A to BX in Excel due to performance (see WinExcelDb::MAX_COLUMNS)


    def write(row, fieldname, value)
      raise "Write error! Column #{fieldname} not found in Worksheet #{@name} " if !@header[fieldname]
      raise "Write error! Selected row is the table header of #{@name} " if row<=1
      raise "Write error! Currently running in READONLY MODE" if Run.mode(@excel_handler)==:readonly
      if @buffered_mode==false then
        @worksheet.Cells(row, @header[fieldname]).Value=value
      end
    end

    def write_formula(row, fieldname, value)
      raise "Write formula error! Column #{fieldname} not found in Worksheet #{@name} " if !@header[fieldname]
      raise "Write formula error! Selected row is the table header of #{@name} " if row<=1
      raise "Write formula error! Currently running in READONLY MODE" if Run.mode(@excel_handler)==:readonly
      if @buffered_mode==false then
        @worksheet.Cells(row, @header[fieldname]).Formula=value if @buffered_mode==false
      end
    end


    def read_formula(row, fieldname)
      raise "Read formula error! Column #{fieldname} not found in Worksheet #{@name} " if !@header[fieldname]
      raise "Read formula error! Selected row is the table header of #{@name} " if row<=1
      value = @worksheet.Cells(row, @header[fieldname]).Formula
      if value then
        return value
      else
        return ""
      end
    end


    def read(row, fieldname)
      raise "Read error! Column #{fieldname} not found in Worksheet #{@name} " if !@header[fieldname]
      raise "Read error! Selected row is the table header of #{@name} " if row<=1
      value = @worksheet.Cells(row, @header[fieldname]).Value
      if value then
        return value
      else
        return ""
      end
    end

    def commit_buffer
      if @buffered_mode then
        dump_range=Array.new()
        (0..@deepest_row_index-2).each_with_index do |counter|
          inner_array=@data_rows[counter].row_value_array
          dump_range[counter]=inner_array
        end

        #delete old entries
        max_col = col_letter(WinExcelDb::MAX_COLUMNS)
        deletion_excelrange=@worksheet.Range("$A$2:$#{max_col}$1048576")
        fullrange=deletion_excelrange.EntireRow
        fullrange.Delete

        #write new entries
        if dump_range.empty? then
          #we need to rescue the empty line in tables with are not seen be mcp because they are empty.
          dump_range[0]=Array.new(WinExcelDb::MAX_COLUMNS, '')
          range=@worksheet.Range("$A$2:$#{max_col}$2")
          range.Value = dump_range
        else
          # the normal way if something is to commit
          upper_corner = "$A$2"
          lower_corner = "$#{max_col}$"+@deepest_row_index.to_s
          range=@worksheet.Range("#{upper_corner}:#{lower_corner}")
          range.Value = dump_range
        end
      else
        raise "Buffer commit was triggered for RowSheet #{@name} but buffered mode was not active"
      end
    end

    def delete_row(row)
      if row <= @deepest_row_index then
        if @buffered_mode == false then
          @worksheet.Rows(row).Delete
          @deepest_row_index = @deepest_row_index - 1
          update_index(row)
        else
          update_index(row)
          @deepest_row_index = @deepest_row_index - 1
        end
      end
    end

    def create_meta_row
      @deepest_row_index +=1
      new_row =DataRow.new(self,@deepest_row_index, @header)
      @data_rows.push(new_row)
      if !@meta_range then
        @meta_range=MetaRange.new
      end
      new_meta_row=MetaRow.new(new_row)
      @meta_range.push(new_meta_row)
      return new_meta_row
    end

    private


    def update_index(row_number)
      @data_rows.delete_at(row_number-2)
      (row_number-2..@data_rows.length-1).each_with_index do |counter|
        @data_rows[counter].index=counter+2
      end
    end

    def create_meta_range
      meta_range=MetaRange.new
      @data_rows.each do |data_row|
        meta_range.push(MetaRow.new(data_row))
      end
      return meta_range
    end

    def array_of_nil?(array)
      outcome=true
      max=20
      if array then
        if array.length < max +1
          max=array.length -1
        end
        (0..max).each do |n|
          if array[n] != '' && array[n]!= nil
            outcome=false
          end
        end
      end
      return outcome
    end

    def get_column_names
      @header=Hash.new
      max_col = col_letter(WinExcelDb::MAX_COLUMNS)
      range=@worksheet.Range("A1:#{max_col}1") #performance!
      columns=range.Rows(1).Columns

      n=0
      columns.each do |col_name|
        n +=1
        header= col_name.Value
        if header then
          raise "Column header #{header} in Worksheet #{@name} is not unique!" if @header[header]
          @header[header] = n
        end
      end
    end

    # Converts a 1-based column index to an Excel column letter string (1=A, 26=Z, 27=AA, ...).
    def col_letter(n)
      result = ''
      while n > 0
        n, rem = (n - 1).divmod(26)
        result = (65 + rem).chr + result
      end
      result
    end

  end
end
