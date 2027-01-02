class Html2Doc
  NOKOHEAD = <<~HERE.freeze
    <!DOCTYPE html SYSTEM
    "http://www.w3.org/TR/xhtml1/DTD/xhtml1-strict.dtd">
    <html xmlns="http://www.w3.org/1999/xhtml">
    <head> <title></title> <meta charset="UTF-8" /> </head>
    <body> </body> </html>
  HERE

  def to_xhtml(xml)
    xml.gsub!(/<\?xml[^<>]*>/, "")
    unless /<!DOCTYPE /.match? xml
      xml = '<!DOCTYPE html SYSTEM
          "http://www.w3.org/TR/xhtml1/DTD/xhtml1-strict.dtd">' + xml
    end
    xml = xml.gsub(/<!--\s*\[([^\<\]]+)\]>/, "<!-- MSWORD-COMMENT \\1 -->")
      .gsub(/<!\s*\[endif\]\s*-->/, "<!-- MSWORD-COMMENT-END -->")
    # Escape & to &amp; in href attributes before XML parsing to prevent stripping
    xml = escape_amp_in_hrefs(xml)
    xml = self_close_void_elements(xml)
    # Whitespace after the root is not document content; moxml 0.7's
    # recover lane duplicates a trailing newline into <body> when the
    # markup is malformed.
    xml = xml.rstrip
    moxml.parse(xml)
  end

  # Escape plain & to &amp; in href attributes
  # This prevents the XML parser from stripping invalid HTML entities during parsing
  def escape_amp_in_hrefs(html)
    # Match href="..." and href='...' separately
    html.gsub(/(href\s*=\s*")([^"]*)"|(href\s*=\s*')([^']*)'/) do
      if Regexp.last_match(1)
        "#{Regexp.last_match(1)}#{Regexp.last_match(2).gsub('&', '&amp;')}\""
      else
        "#{Regexp.last_match(3)}#{Regexp.last_match(4).gsub('&', '&amp;')}'"
      end
    end
  end

  DOCTYPE = <<~DOCTYPE.freeze
    <!DOCTYPE html SYSTEM "http://www.w3.org/TR/xhtml1/DTD/xhtml1-strict.dtd">
  DOCTYPE

  # HTML void elements: serialized with a short-form end tag; every
  # other empty element is written as a start/end-tag pair.
  VOID_ELEMENTS = %w(
    area base basefont br col frame hr img input isindex link meta param
  ).freeze

  # XHTML void elements written in HTML short form (`<img ...>`) are
  # self-closed before parsing when a closing tag follows: moxml 0.7's
  # recover lane leaves them open and misnests the following closing
  # tag. A trailing void element directly before `</body>`/`</html>`
  # keeps its existing serialization.
  VOID_TAG_RE = %r{<(#{VOID_ELEMENTS.join('|')})(?=[\s/>])(?:[^>"']|"[^"]*"|'[^']*')*>}i

  def self_close_void_elements(html)
    return html unless /<(?:#{VOID_ELEMENTS.join('|')})\b/i.match?(html)

    out = +""
    pos = 0
    while pos < html.length
      open_at, close_at = next_literal_region(html, pos)
      stop = open_at || html.length
      out << self_close_void_tags(html[pos...stop])
      break unless open_at

      out << html[open_at...close_at]
      pos = close_at
    end
    out
  end

  def self_close_void_tags(chunk)
    chunk.gsub(VOID_TAG_RE) do |tag|
      match_end = Regexp.last_match.end(0)
      following = chunk[match_end..]
      if tag.end_with?("/>") ||
          !following.match?(/\A\s*<\/(?!(?:body|html)\b)/i)
        tag
      else
        "#{tag[0...-1]}/>"
      end
    end
  end

  def from_xhtml(xml)
    prepare_xhtml_serialization(xml)
    result = xml.to_xml(indent: 0, expand_empty: false)
      .sub(%{ xmlns="http://www.w3.org/1999/xhtml"}, "")
      .sub(DOCTYPE, "").gsub(%{ />}, "/>")
      .gsub(/<!-- MSWORD-COMMENT (.+?) -->/, "<!--[\\1]>")
      .gsub(/<!-- MSWORD-COMMENT-END -->/, "<![endif]-->")
      .gsub("\n--&gt;\n", "\n-->\n")
    result = %(<?xml version="1.0"?>\n#{result}) unless result.start_with?("<?xml")
    result = escape_non_ascii(result)
    # Unescape &amp; to & in href attributes for proper URL handling
    unescape_amp_in_hrefs(result)
  end

  # Serializer parity: empty non-void elements are paired, and anchors
  # carrying @name are also given @id, matching the output shape of
  # the previous serializer.
  def prepare_xhtml_serialization(doc)
    doc.traverse.each do |node|
      next unless node.element?

      mirror_anchor_id(node)
      pair_empty_element(doc, node)
    end
  end

  def mirror_anchor_id(node)
    return unless node.name == "a" && node["name"] && !node["id"]

    node["id"] = node["name"]
  end

  def pair_empty_element(doc, node)
    return unless node.children.empty?
    return if VOID_ELEMENTS.include?(node.name.downcase)

    node.add_child(doc.create_text(""))
  end

  # The previous serializer escaped every non-ASCII character as a
  # hexadecimal character reference outside comments, CDATA sections
  # and processing instructions.
  LITERAL_BOUNDARIES = {
    "<![CDATA[" => "]]>", "<!--" => "-->", "<?" => "?>"
  }.freeze

  def escape_non_ascii(xml)
    return xml if xml.ascii_only?

    out = +""
    pos = 0
    while pos < xml.length
      open_at, close_at = next_literal_region(xml, pos)
      stop = open_at || xml.length
      out << escape_non_ascii_chunk(xml[pos...stop])
      break unless open_at

      out << xml[open_at...close_at]
      pos = close_at
    end
    out
  end

  def next_literal_region(xml, pos)
    best = nil
    LITERAL_BOUNDARIES.each do |opener, closer|
      idx = xml.index(opener, pos)
      next if idx.nil? || (best && idx >= best[0])

      close = xml.index(closer, idx + opener.length) || xml.length
      best = [idx, close + closer.length]
    end
    best
  end

  def escape_non_ascii_chunk(chunk)
    chunk.gsub(/[^\x00-\x7f]/) { |c| format("&#x%X;", c.ord) }
  end

  # Unescape &amp; to & in href attributes only
  # This ensures URLs work correctly in Word while preserving &amp; in text
  def unescape_amp_in_hrefs(html)
    # Match href="..." and href='...' separately
    html.gsub(/(href\s*=\s*")([^"]*)"|(href\s*=\s*')([^']*)'/) do
      if Regexp.last_match(1)
        "#{Regexp.last_match(1)}#{Regexp.last_match(2).gsub('&amp;', '&')}\""
      else
        "#{Regexp.last_match(3)}#{Regexp.last_match(4).gsub('&amp;', '&')}'"
      end
    end
  end

  def msword_fix(doc)
    # brain damage in MSWord parser
    doc.gsub!(%r{<w:DoNotOptimizeForBrowser></w:DoNotOptimizeForBrowser>},
              "<w:DoNotOptimizeForBrowser/>")
    doc.gsub!(%r{<span style="mso-special-character:footnote"/>},
              '<span style="mso-special-character:footnote"></span>')
    doc.gsub!(%r{<div style="mso-element:footnote-list"></div>},
              '<div style="mso-element:footnote-list"/>')
    doc.gsub!(%r{(<a style="mso-comment-reference:[^<>/]+)/>}, "\\1></a>")
    doc.gsub!(%r{<link rel="File-List"}, "<link rel=File-List")
    doc.gsub!(%r{<meta http-equiv="Content-Type"},
              "<meta http-equiv=Content-Type")
    doc.gsub!(%r{></m:jc>}, "/>")
    doc.gsub!(%r{></v:stroke>}, "/>")
    doc.gsub!(%r{></v:f>}, "/>")
    doc.gsub!(%r{></v:path>}, "/>")
    doc.gsub!(%r{></o:lock>}, "/>")
    doc.gsub!(%r{></v:imagedata>}, "/>")
    doc.gsub!(%r{></w:wrap>}, "/>")
    doc.gsub!(%r{<(/)?m:(span|em)\b}, "<\\1\\2")
    doc.gsub!(%r{&tab;|&amp;tab;},
              '<span style="mso-tab-count:1">&#xA0; </span>')
    doc.split(%r{(<m:oMath>|</m:oMath>)}).each_slice(4).map do |a|
      a.size > 2 and a[2] = a[2].gsub(/>\s+</, "><")
      a
    end.join
  end

  PRINT_VIEW = <<~XML.freeze

    <xml>
    <w:WordDocument>
    <w:View>Print</w:View>
    <w:Zoom>100</w:Zoom>
    <w:DoNotOptimizeForBrowser/>
    </w:WordDocument>
    </xml>
    <meta http-equiv='Content-Type' content="text/html; charset=utf-8"/>
  XML

  def namespace(root)
    { o: "urn:schemas-microsoft-com:office:office",
      w: "urn:schemas-microsoft-com:office:word",
      v: "urn:schemas-microsoft-com:vml",
      m: "http://schemas.microsoft.com/office/2004/12/omml" }.each { |k, v| root.add_namespace_definition(k.to_s, v) }
  end

  def rootnamespace(root)
    root.add_namespace(nil, "http://www.w3.org/TR/REC-html40")
  end
end
