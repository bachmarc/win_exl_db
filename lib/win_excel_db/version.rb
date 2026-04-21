module WinExcelDb
  VERSION = "0.1.0"

  # Maximum number of columns read/written per row.
  # Excel columns A..BX = 76. Increase if your sheets are wider.
  MAX_COLUMNS = 76
end
