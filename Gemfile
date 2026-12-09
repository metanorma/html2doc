Encoding.default_external = Encoding::UTF_8
Encoding.default_internal = Encoding::UTF_8

source "https://rubygems.org"
git_source(:github) { |repo| "https://github.com/#{repo}" }

gemspec

group :development, :test do
  gem "canon", "~> 0.3"
  gem "debug"
  gem "guard", "~> 2.14"
  gem "guard-rspec", "~> 4.7"
  gem "rake", "~> 12.0"
  gem "rspec", "~> 3.6"
  gem "rspec-match_fuzzy", "~> 0.2.0"
  gem "rubocop", "~> 1"
  gem "rubocop-performance"
  gem "rubocop-rake"
  gem "rubocop-rspec"
  gem "simplecov", "~> 0.15"
  gem "timecop", "~> 0.9"
end

eval_gemfile("Gemfile.devel") rescue nil
