require_relative 'meta_row'

module WinExcelDb
  class MetaRange

    # attr_accessor :row_sheet
    attr_accessor :meta_rows

    def initialize
      @meta_rows = Array.new
    end

    def length
      return @meta_rows.length
    end

    def shuffle!
      @meta_rows.shuffle!
    end

    def push(meta_row)
      if !@meta_rows.include?(meta_row) then
        @meta_rows.push(meta_row)
      end
    end

    def exclude_row(meta_row)
      @meta_rows.delete(meta_row)
    end

    def sort_by!(&block)
      @meta_rows.sort_by! &block
    end

    def sort_by(&block)
      new_meta_rows = @meta_rows.sort_by &block
      new_meta_range = MetaRange.new
      new_meta_range.meta_rows = new_meta_rows
    end

    def take!(count)
      @meta_rows = @meta_rows.take(count)
    end

    def take(count)
      new_meta_range = MetaRange.new
      new_meta_range.meta_rows = @meta_rows.take(count)
      return new_meta_range
    end

    def take_rows(count)
      return @meta_rows.take(count)
    end

    def each
      @meta_rows.each do |row|
        yield(row)
      end
    end

    def leftjoin!(*args)
      case args.size
      when 3
        self_field = args[0]
        self_field2 = nil
        joining_range = args[1]
        joining_field = args[2]
        joining_field2 = nil
      when 5
        self_field = args[0]
        self_field2 = args[1]
        joining_range = args[2]
        joining_field = args[3]
        joining_field2 = args[4]
      end

      @meta_rows.each do |self_row|
        hit = false

        joining_range.meta_rows.each do |joining_row|
          # Vergleiche erstes Feld
          first_match = (self_row.read(self_field) == joining_row.read(joining_field))
          # Zweites Feld nur vergleichen, wenn angegeben, sonst true
          second_match = self_field2.nil? || (self_row.read(self_field2) == joining_row.read(joining_field2))

          if first_match && second_match
            joining_row.data_rows.each_value do |joining_data_row|
              self_row.add(joining_data_row)
              hit = true
            end
            break if hit
          end
        end
      end
    end

    def leftjoin(*args)
      case args.size
      when 3
        self_field = args[0]
        self_field2 = nil
        joining_range = args[1]
        joining_field = args[2]
        joining_field2 = nil
      when 5
        self_field = args[0]
        self_field2 = args[1]
        joining_range = args[2]
        joining_field = args[3]
        joining_field2 = args[4]
      end
      new_range = MetaRange.new
      new_meta_rows = new_range.meta_rows
      # creating a deep copy of own meta_rows in new MetaRange filled with old DataRows
      @meta_rows.each do |meta_row|
        new_meta_rows.push(meta_row)
      end

      new_range.leftjoin!(self_field, self_field2, joining_range, joining_field, joining_field2)

      return new_range
    end

    def selection!(field = '', value = '')
      new_meta_rows = Array.new

      @meta_rows.each do |meta_row|
        if !(block_given?) then
          if value.is_a?(String) then
            if value == meta_row.read(field) then
              new_meta_rows.push(meta_row)
            end
          else
            # is regex
            if value === meta_row.read(field) then
              # three equals!
              new_meta_rows.push(meta_row)
            end
          end
        else
          # is a block!
          if yield(meta_row) then
            new_meta_rows.push(meta_row)
          end
        end

      end
      @meta_rows.clear
      new_meta_rows.each do |row|
        @meta_rows.push(row)
      end
    end

    def selection(field = '', value = '')
      new_range = MetaRange.new
      new_meta_rows = new_range.meta_rows
      @meta_rows.each { |meta_row| new_meta_rows.push(meta_row) }
      if block_given?
        new_range.selection!(field, value) { |row| yield row }
      else
        new_range.selection!(field, value)
      end
      return new_range
    end

    def innerjoin!(*args)
      new_array = []

      case args.size
      when 3
        self_field = args[0]
        self_field2 = nil
        joining_range = args[1]
        joining_field = args[2]
        joining_field2 = nil
      when 5
        self_field = args[0]
        self_field2 = args[1]
        joining_range = args[2]
        joining_field = args[3]
        joining_field2 = args[4]
      end

      @meta_rows.each do |self_row|
        hit = false
        joining_range.meta_rows.each do |joining_row|
          first_match = (self_row.read(self_field) == joining_row.read(joining_field))
          second_match = self_field2.nil? || (self_row.read(self_field2) == joining_row.read(joining_field2))

          if first_match && second_match
            joining_row.data_rows.each_value do |joining_data_row|
              self_row.add(joining_data_row)
              hit = true
            end
            new_array << self_row
            break if hit
          end
        end
      end

      @meta_rows.clear
      new_array.each do |row|
        @meta_rows << row
      end
    end

    def innerjoin(*args)
      case args.size
      when 3
        self_field = args[0]
        self_field2 = nil
        joining_range = args[1]
        joining_field = args[2]
        joining_field2 = nil
      when 5
        self_field = args[0]
        self_field2 = args[1]
        joining_range = args[2]
        joining_field = args[3]
        joining_field2 = args[4]
      end
      new_range = MetaRange.new
      new_meta_rows = new_range.meta_rows
      @meta_rows.each do |meta_row|
        new_meta_rows.push(meta_row)
      end
      new_range.innerjoin!(self_field, self_field2, joining_range, joining_field, joining_field2)
      return new_range
    end

    def to_sheet
    end

    def to_html
    end

  end
end
