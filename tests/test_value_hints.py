"""Value lookup ignores matches inside longer words and honours owner-kept synonyms (fix 4)."""

from xlrag.sql import value_hints


def hints(question, con, parsed, embedder, **kwargs):
    _, _, cards = parsed
    return value_hints(question, con, cards, embedder, **kwargs)


def test_pacific_northwest_is_not_the_north_region(con, parsed, embedder):
    got = hints("What was Pacific Northwest revenue in Q3?", con, parsed, embedder)
    assert not any("'North'" in h for h in got)


def test_lowest_is_not_the_west_region(con, parsed, embedder):
    got = hints("Which region had the lowest Q4 sales?", con, parsed, embedder)
    assert not any("'West'" in h for h in got)


def test_whole_word_and_plural_matches_still_work(con, parsed, embedder):
    assert "orders.region = 'West'" in hints("What was West revenue in Q3?", con, parsed, embedder)
    assert "orders.region = 'West'" in hints("west coast revenue", con, parsed, embedder)


def test_synonym_maps_a_phrase_to_a_cell_value(con, parsed, embedder):
    got = hints("What was Pacific Northwest revenue in Q3?", con, parsed, embedder,
                synonyms={"region": {"pacific northwest": "West"}})
    assert got[:2] == ["orders.region = 'West'", "regional_summary.region = 'West'"]
    assert not any("'North'" in h for h in got)
