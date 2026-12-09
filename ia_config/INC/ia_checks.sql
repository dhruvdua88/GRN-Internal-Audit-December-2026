-- GRNCONNECT INC: the company's own internal audit checks.
--
-- A check written here with the same ID replaces the common one (ia_config/ia_checks.sql) for INC only. Aman and DMCC never read this file.
-- Source: adversarial review of the September 2026 INC report against the Apr-Oct 2026 day book (09-12-2026). GRN's own remarks on
-- the INC checks are still awaited; when they arrive, add them here.

-- @check DP1 | INC | Same bank or card reference and amount on more than one voucher (new: meeting 04-Dec-2026)
-- INC: its JP Morgan narrations carry the bank's reference as "TRN: 0152618247FC" (also IMAD or SSN). The common pattern does not
-- read that, so receipts and payments were not being tested. The layout is added here.
-- Duplicate card / bank entries and repeated cheques. The bank's own transaction reference is the third field of a bank-statement
-- narration ("02 Apr 2026<tab>02 Apr 2026<tab>033CMDB261040002<tab>Cheque Deposit ..."); a card receipt quotes the gateway order
-- ("ORD-20261020090703"); a cheque is read from "Chq No 012165". Vouchers are compared, never the debit and credit lines of one voucher,
-- and only vouchers with the same total: one reference on different amounts (a transfer and its bank charge) is not a duplicate.
-- The first voucher carries no amount; each further copy carries its total, so the sheet total is the value that may be double.
with v as (select guid, any_value(vdate) vdate, any_value(vtype) vtype, any_value(vno) vno, any_value(party) party, any_value(booking_key) bk,
    any_value(narration) n, round(sum(debit),2) tot
  from v_lines where vclass not in ('SALE','PURCHASE','CREDIT_NOTE','DEBIT_NOTE','SUPPLIER_CLAIM') group by guid),
t as (select *, coalesce(
    nullif(regexp_extract(n, '^[0-9]{1,2} [A-Za-z]{3} [0-9]{4}\t[0-9]{1,2} [A-Za-z]{3} [0-9]{4}\t([A-Za-z0-9/-]{6,})\t', 1), ''),
    nullif(regexp_extract(n, '(ORD-[0-9]{10,})', 1), ''),
    nullif(regexp_extract(n, '(?i)\b(?:TRN|IMAD|SSN)[:= ]+([0-9A-Za-z]{6,})', 1), ''),
    nullif(regexp_extract(n, '(?i)\bch(?:q|eque)\.?\s*(?:no\.?)?\s*:?\s*([0-9]{5,})', 1), '')) bref from v),
d as (select bref, tot, count(*) k, string_agg(vtype||' '||vno||' ('||strftime(vdate,'%d-%m-%Y')||')', '; ' order by vdate, vno) lst
  from t where bref is not null and tot > 0 and guid not in (select guid from staff_voucher) group by bref, tot having count(*) > 1),
x as (select t.*, d.k, d.lst, row_number() over (partition by t.bref, t.tot order by t.vdate, t.vno) rn from t join d using(bref, tot))
select vdate, vtype, vno, party, null, bk, case when rn > 1 then tot end,
  case when rn = 1 then 'First voucher' else 'Copy '||(rn-1) end||' of reference '||bref||' for '||tot||', which is on '||k||' different vouchers: '||left(lst,300)||
  '. Check the bank or card statement: was the money received or paid once or '||k||' times? If once, the later voucher is a duplicate.'
from x order by bref, rn;

-- @check JV3 | INC | Journals posted on the last three days of the month to P&L ledgers
-- INC: the fortnightly payroll journals (salary, withholding, social security, Medicare) are routine and are left out, so the
-- month-end list is the entries that need a working.
select l.vdate, l.vtype, l.vno, l.party, l.ledger, l.booking_key, l.amount, 'Narration: '||coalesce(nullif(l.narration,''),'(none)')
from v_lines l cross join thr t where l.vclass='JOURNAL' and day(l.vdate) >= day(last_day(l.vdate))-2
  and l.cls in ('REVENUE','OTHER_DIRECT_INCOME','SUPPLIER_COST','DIRECT_COST','OVERHEAD','OTHER_INCOME','FX') and abs(l.amount) >= t.journal_min/10
  and not regexp_matches(l.ledger, '(?i)salary|with-?holding|social security|medicare|employer cont');
