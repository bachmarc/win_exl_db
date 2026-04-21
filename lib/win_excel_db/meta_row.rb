module WinExcelDb
  class MetaRow

  #
  #Container for DataRows from different tables in one virtual => MetaRow
  #
    attr_reader :data_rows

    def initialize(data_row=nil)
      @fields=Hash.new
      @sheets=Hash.new
      @data_rows=Hash.new
      if data_row then
        add(data_row)
      end
    end

    def add(row)
      @data_rows[row.name]=row
    end


    #Returns empty string in case a DataRow is not part of this MetaRow
    def read(field)
      if  @data_rows[get_sheet(field)] then
        @data_rows[get_sheet(field)].read(get_field(field))
      else
        return ""
      end
    end

    def read_formula(field)
      if  @data_rows[get_sheet(field)] then
        @data_rows[get_sheet(field)].read_formula(get_field(field))
      else
        return ""
      end
    end

    #test if MetaRow has a DataRow of a specific row_sheet. Checks only the sheet part, not the field.
    def include?(field)
      return @data_rows[get_sheet(field)]
    end

    def write(field, value)
      cur_sheet=get_sheet(field)
      cur_field=get_field(field)
      raise "Write error! MetaRow has no DataRow of a Sheet \"#{cur_sheet}\" but is asked to write to its field \"#{cur_field}\"" if !@data_rows[cur_sheet]
      @data_rows[cur_sheet].write(cur_field, value)
    end

    def write_formula(field, value)
      cur_sheet=get_sheet(field)
      cur_field=get_field(field)
      raise "Write error! MetaRow has no DataRow of a Sheet \"#{cur_sheet}\" but is asked to write to its field \"#{cur_field}\"" if !@data_rows[cur_sheet]
      @data_rows[cur_sheet].write_formula(cur_field, value)
    end

    def delete_row(name) #a data row is deleted, not a meta row!
      data_row=@data_rows[name]
      if data_row then
        @data_rows.delete(name)
        data_row.delete
      end
    end

    private
    def get_sheet(field)
      if !@sheets[field] then
        field  =~ /(.*)\.(.*)/
        @sheets[field]=$1
      else
        return @sheets[field]
      end
    end

    def get_field(field)
      if !@fields[field] then
        field  =~ /(.*)\.(.*)/
        @fields[field]=$2
      else
        return @fields[field]
      end
    end

  end
end
