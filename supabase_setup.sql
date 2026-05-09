-- ============================================================
-- Run this ONCE in Supabase → SQL Editor
-- ============================================================

CREATE TABLE IF NOT EXISTS tasks (
    id        SERIAL PRIMARY KEY,
    task      TEXT NOT NULL,
    added_by  TEXT NOT NULL,
    added_on  TEXT NOT NULL
);

-- ============================================================
-- Default tasks (initial load)
-- ============================================================

INSERT INTO tasks (task, added_by, added_on) VALUES
('Glimpse early morning events - (Currency Converter XE, FactEntry Get Missing ISIN, Upload Missing ISIN)', 'OPS', 'Initial Load'),
('SharpeMarket Checklist, SharpeMarket Events at 6:30 AM',                                                 'OPS', 'Initial Load'),
('Glimpse File Check at 8 AM & 9 AM',                                                                      'OPS', 'Initial Load'),
('Glimpse Part 1 & 2',                                                                                     'OPS', 'Initial Load'),
('Glimpse File Check at 10:30 AM',                                                                         'OPS', 'Initial Load'),
('Glimpse File Check at 12 PM',                                                                            'OPS', 'Initial Load'),
('SharpeMarket Event at 1:45 PM',                                                                         'OPS', 'Initial Load'),
('LT SFTP File Upload',                                                                                    'OPS', 'Initial Load'),
('vSondhi Prod Checklist',                                                                                 'OPS', 'Initial Load');
