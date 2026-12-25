from ymaps_excel_export.offline_html import parse_side_panel_items

def test_offline_parse_basic():
    html = """
    <div data-object="search-list-item" data-id="111" data-coordinates="37.1,55.1">
      <div class="search-business-snippet-view__title">Org</div>
      <a class="search-business-snippet-view__address">Addr</a>
      <a class="search-business-snippet-view__category">Cat</a>
      <span class="business-rating-badge-view__rating-text">4,8</span>
      <span class="business-rating-amount-view">27 отзывов</span>
    </div>
    """
    items = parse_side_panel_items(html)
    assert len(items) == 1
    assert items[0]["oid"] == "111"
    assert items[0]["rating"] == "4.8"
    assert items[0]["count"] == "27"
