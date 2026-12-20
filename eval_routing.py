from xlrag.router import route_heuristic

LABELLED = [
    ("Which order had bent tent poles?", "retrieve"),
    ("Which customer wants to private-label trekking poles?", "retrieve"),
    ("What did Gulf Coast say about hurricanes?", "retrieve"),
    ("What does reason code DEF mean?", "retrieve"),
    ("Who is the account manager for Harbor Trail Shop?", "retrieve"),
    ("Do large refunds need approval?", "retrieve"),
    ("What was West revenue in Q3?", "sql"),
    ("Which three customers brought in the most revenue?", "sql"),
    ("How many orders included camp stoves?", "sql"),
    ("Total refunds issued in 2026?", "sql"),
    ("Average order value for the North region?", "sql"),
    ("Revenue by quarter for East", "sql"),
    ("Which product sold the most units?", "sql"),
    ("What did Cascade Climbing order in September?", "sql"),   # list rows: SQL filter beats retrieval
    ("List every order with a complaint in the notes", "retrieve"),
    ("Which region had the lowest Q4 sales?", "sql"),
]
wrong = [(q, want, route_heuristic(q).path) for q, want in LABELLED if route_heuristic(q).path != want]
print(f"heuristic router: {len(LABELLED) - len(wrong)}/{len(LABELLED)} correct")
for q, want, got in wrong:
    print(f"  MISROUTED: {q!r} -> {got} (want {want})")
