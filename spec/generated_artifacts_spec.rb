require "open3"

RSpec.describe "Generated spec artifacts" do
  it "keeps conversion output out of the Git index" do
    artifacts = %w[
      det_header_test.doc
      spec/det_test.doc
      spec/header_img1.html
      test.doc
    ]
    tracked, error, status = Open3.capture3(
      "git", "ls-files", "--", *artifacts, chdir: File.expand_path("..", __dir__),
    )

    expect(status.success?).to be(true), error
    expect(tracked.lines.map(&:chomp)).to be_empty
  end
end
