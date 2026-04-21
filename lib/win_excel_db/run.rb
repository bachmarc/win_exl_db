module WinExcelDb
  class Run

    def self.set_mode(excel_handler, modus)
      if !@modus then
        @modus=Hash.new
      end
      @modus[excel_handler] = 'readonly'
      @modus[excel_handler] = :writing if modus=='writing'
    end

    def self.mode(excel_handler)
      if !@modus then
        @modus=Hash.new
        @modus[excel_handler] = 'readonly'
      end
      @modus[excel_handler]
    end
  end
end
