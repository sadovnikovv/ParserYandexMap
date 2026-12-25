from ymaps_excel_export.web_enrich import extract_jsonld_blocks, parse_web_jsonld_rating, parse_web_contacts_fast

def test_jsonld_rating():
    html = """
    <html><head>
    <script type="application/ld+json">
      {"aggregateRating": {"ratingValue": "4.9", "reviewCount": "123"}}
    </script>
    </head></html>
    """
    blocks = extract_jsonld_blocks(html)
    rating, reviews = parse_web_jsonld_rating(blocks)
    assert rating == "4.9"
    assert reviews == "123"

def test_contacts_fast_tel_mailto():
    html = """
    <html><body>
      <a href="tel:+79991112233">call</a>
      <a href="mailto:test@example.com">mail</a>
    </body></html>
    """
    r = parse_web_contacts_fast(html)
    assert "+79991112233" in r["telephones"]
    assert "test@example.com" in r["emails"]
