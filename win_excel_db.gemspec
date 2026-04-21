# coding: utf-8
lib = File.expand_path('../lib', __FILE__)
$LOAD_PATH.unshift(lib) unless $LOAD_PATH.include?(lib)
require 'win_excel_db/version'

Gem::Specification.new do |spec|
  spec.name          = 'win_excel_db'
  spec.version       = WinExcelDb::VERSION
  spec.authors       = ['bachmarc']
  spec.email         = ['marc.bach@sap.com']

  spec.summary       = 'Use Excel workbooks as a relational database via win32ole'
  spec.description   = 'Provides RowSheet, DataRow, MetaRow and MetaRange — an ORM-like layer ' \
                       'over Excel worksheets with buffered writes, left/inner joins and selections.'
  spec.homepage      = 'https://github.com/bachmarc/win_exl_db'
  spec.license       = 'MIT'

  spec.metadata = {
    'source_code_uri'   => 'https://github.com/bachmarc/win_exl_db',
    'bug_tracker_uri'   => 'https://github.com/bachmarc/win_exl_db/issues',
    'changelog_uri'     => 'https://github.com/bachmarc/win_exl_db/blob/main/CHANGELOG.md'
  }

  spec.files         = Dir['lib/**/*.rb'] + ['README.md', 'Gemfile', 'Rakefile', 'win_excel_db.gemspec']
  spec.require_paths = ['lib']

  spec.required_ruby_version = '>= 2.7'

  spec.add_runtime_dependency 'win32ole', '~> 1.8'

  spec.add_development_dependency 'bundler',  '~> 2.0'
  spec.add_development_dependency 'rake',     '~> 13.0'
  spec.add_development_dependency 'minitest', '~> 5.0'
end
