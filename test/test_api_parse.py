from ymaps_excel_export.config import Settings
from ymaps_excel_export.yandex_api import company_from_feature

def test_company_from_feature_minimal():
    st = Settings()
    feature = {
        "properties": {
            "CompanyMetaData": {
                "id": "123",
                "name": "Test Org",
                "address": "Moscow",
                "rating": 4.7,
                "reviewCount": 10,
                "Phones": [{"formatted": "+7 999 111-22-33", "type": "phone"}],
                "Categories": [{"name": "Cat1"}, {"name": "Cat2"}],
            },
            "uri": "ymapsbm1://org?oid=123",
        },
        "geometry": {"coordinates": [37.6, 55.7]},
    }
    c = company_from_feature(feature, st)
    assert c is not None
    assert c.ID == "123"
    assert c.Название == "Test Org"
    assert c.Долгота == "37.6"
    assert c.Широта == "55.7"
    assert c.Категория_1 == "Cat1"
