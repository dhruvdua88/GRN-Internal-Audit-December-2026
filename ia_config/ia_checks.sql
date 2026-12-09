-- Internal Audit checks for the TB Builder "Internal Audit" tab.
-- Adapted from the GRN IA Desk rule pack v1.1.0 (checks.sql, 00_views.sql). The test behind each check is the IA Desk's; the SQL is
-- rewritten for this app: one company per run, the app's own Parquet files, and the narration formats seen in the Tally day book.
--
-- Tables the app builds before this file runs (ia_report.py):
--   lines   one row per day book line: vdate, vtype, vno, vref, party, narration, guid, ledger, drcr, src_row,
--           amount (credit +, debit -), debit, credit, fx_ccy (base currency when the line has none), fx_amount
--   ledgers ledger, parent, primary_group        (ledger.parquet: every ledger master with its group)
--   tb      the app's checked trial balance       (trial_balance.parquet: opening / movement / closing per ledger)
--   thr     one row of limits for the company     (ia_config/thresholds.csv)
--   per     period_start, period_end, period_label
--   meta    entity, currency
--   staff_ledger(ledger) / staff_voucher(guid)    staff advances, staff loans and imprest: left out of every check
--
-- Every check returns: vdate, vtype, vno, party, ledger, booking_key, amount, detail
-- Checks BS1 and BS2 are this app's own: they read the trial balance, which the IA Desk did not have.
-- A block starts with "-- @check ID | APPLIES | title". APPLIES is ALL or a list of company codes (AMAN, DMCC, INC).
-- Differences from the IA Desk worth knowing are noted under the check as "Adapted:".

-- @view
-- Adapted: booking keys. The DMCC / INC day books carry the GRN number on almost every line ("GRN-2607-17791" or "GRN-202608-2782280")
-- and the BID only rarely, while purchases and credit notes also quote the customer invoice ("INV2627DMCC/10248", "INV/26-27/INTL/046365").
-- Order used: own BID; BID via the GRN number; BID via the invoice reference; own GRN; GRN via the invoice reference.
-- Group names are compared without regard to capitals (Tally writes "Cash-in-Hand"; the IA Desk compared "Cash-in-hand").
-- Adapted: stay-date styles. The first date in the narration is the check-in. Styles seen in the day books: "07-SEP-2026" (DMCC own series),
-- "10-Jun-27" / "6-Sep-26" (INTL series: most DMCC vouchers), "09/Jul/26", "9 Jul 26" and "9/16/2026" (DXB series, month first).
create or replace temp macro checkin_of(n) as coalesce(
    try_strptime(regexp_extract(n, '([0-9]{2}-[A-Za-z]{3}-[0-9]{4})(?:[^0-9]|$)', 1), '%d-%b-%Y'),
    try_strptime(regexp_extract(n, '(?:^|[^0-9])([0-9]{1,2}-[A-Za-z]{3}-[0-9]{2})(?:[^0-9]|$)', 1), '%d-%b-%y'),
    try_strptime(regexp_extract(n, '([0-9]{2}/[A-Za-z]{3}/[0-9]{2})', 1), '%d/%b/%y'),
    try_strptime(regexp_extract(n, '([0-9]{1,2} [A-Za-z]{3} [0-9]{2})(?:[^0-9]|$)', 1), '%d %b %y'),
    try_strptime(regexp_extract(n, '(?:^|[^0-9/])([0-9]{1,2}/[0-9]{1,2}/[0-9]{4})(?:[^0-9]|$)', 1), '%m/%d/%Y'),
    try_strptime(regexp_extract(n, '(?:^|[^0-9/])([0-9]{1,2}/[0-9]{1,2}/[0-9]{4})(?:[^0-9]|$)', 1), '%d/%m/%Y'))::date;

-- Ledgers that are holding accounts by name: suspense, test parties, unidentified / unclaimed / disputed / miscellaneous credits.
-- BS2 lists their closing balances; BS1 leaves them out so that no balance is listed twice.
create or replace temp macro holding_text(t) as regexp_matches(t,
    '(?i)suspense|\btest\b|unidentif|unclaim|unallocat|disput|misc\.? ?credit|unknown');

create or replace temp macro staff_text(t) as regexp_matches(t,
    '(?i)IMPREST|(STAFF|EMPLOYEE|EMPLOYEES|SALARY)[^|]{0,30}(ADVANCE|ADVANCES|LOAN|LOANS)|(ADVANCE|ADVANCES|LOAN|LOANS)\s*(TO|FOR|-|:)?\s*(THE\s+)?(STAFF|EMPLOYEE|EMPLOYEES|SALARY)');

-- A voucher number shown with the leading zeros of its series (NS1).
create or replace temp macro padn(n, w) as lpad(n::varchar, greatest(w, length(n::varchar))::int, '0');

-- The supplier's confirmation number of a purchase: the voucher reference where the day book has one, else the last word of the
-- narration that holds a digit, once GRN / BID / invoice / order numbers are taken out (INTL narrations end with the GRN number,
-- which is ours, not the supplier's). Used by BC4 and booking_refs so the report reads it one way everywhere. A value shorter than
-- 5 characters ("0002") or starting with GRN (our own numbers) is not a confirmation.
create or replace temp macro conf_pick(c) as case when length(c) >= 5 and not regexp_matches(c, '(?i)^GRN') then c end;
create or replace temp macro conf_of(vref, n) as coalesce(
    case when not regexp_matches(trim(vref), '^(GRN-|BID-|INV|SKT|ORD-)') then conf_pick(nullif(trim(vref), '')) end, conf_pick(nullif(regexp_extract(
    rtrim(regexp_replace(n, 'GRN-[0-9]{4,6}-[0-9]+|BID-?[0-9]+|(?:INV|SKT)[0-9A-Za-z/-]*/[0-9]+|ORD-[0-9]+|[0-9]{1,2}[-/ ][A-Za-z]{3}[-/ ][0-9]{2,4}', ' ', 'g'), ' ,;.'),
    '([A-Za-z0-9-]*[0-9][A-Za-z0-9-]*)$', 1), '')));

-- The guest's name in a sale or purchase narration ("INV/26-27/INTL/003976,TAMARA CLARK,3-Jun-26,..." or "... Mr. John Smith 12 ..."),
-- and a key to compare names: the whole name, letters only, capitals and titles ignored (two guests who share a first name differ).
create or replace temp macro guest_of(n) as nullif(regexp_replace(upper(trim(coalesce(nullif(regexp_extract(n, 'M[rs]s?\.\s*([A-Za-z ]+?)\s+[0-9]', 1), ''),
    case when n like '%,%' then split_part(n, ',', 2) end, ''))), '^(MRS|MR|MS|MISS|DR)(\.\s*|\s+)', ''), '');
create or replace temp macro guest_key(n) as nullif(regexp_replace(lower(coalesce(guest_of(n), '')), '[^a-z]', '', 'g'), '');

-- The month a booking was made, read from its GRN number (GRN-202510-2161515 -> Oct 2025, GRN-2607-17791 -> Jul 2026).
create or replace temp macro grn_month(k) as try_strptime(coalesce(nullif(regexp_extract(k, '^GRN-(20[0-9]{4})-', 1), ''),
    '20' || nullif(regexp_extract(k, '^GRN-([0-9]{4})-', 1), '')), '%Y%m')::date;

-- Approval quoted in a narration: approve / approval (with the usual typos), authorised, sanctioned, "OK to go", "as per ... sir".
-- A request for approval ("please give us approval", "approval awaited") is not an approval.
create or replace temp macro approval_of(n) as case when not regexp_matches(n,
    '(?i)(give|need|needs|request|requested|seek|seeking|pending|awaiting|awaited|waiting)\s+(us\s+|for\s+|the\s+|your\s+)*ap+[aeo]?r+[aeo]?v|ap+[aeo]?r+[aeo]?v[a-z]*\s+(is\s+)?(pending|awaited|required|needed)')
    then nullif(trim(regexp_extract(n,
    '(?i)((ap+[aeo]?r+[aeo]?v[a-z]*|authori[sz][a-z]*|sanction[a-z]*|ok(ay)? to [a-z]+|permission|as per( [a-z]+){1,4} (sir|madam|ma''am))[^,;|]{0,60})', 1)), '') end;

-- Speed: v_lines, v_vouchers and v_booking_pl are built once as tables (not views), so the regular expressions and the
-- booking-key joins run once per report instead of once per check.
create or replace temp table v_lines as
with r as (
  select l.*,
    nullif(regexp_extract(l.narration, 'BID-([0-9]+)', 1), '') as own_bid,
    nullif(regexp_extract(l.narration, '(GRN-[0-9]{4,6}-[0-9]+)', 1), '') as grn_no,
    nullif(regexp_extract(l.narration, '((?:INV|SKT)[0-9A-Za-z/-]*/[0-9]+)', 1), '') as inv_ref,
    max(case when l.ledger ilike '%disput%' then 1 else 0 end) over (partition by l.guid) as is_claim
  from lines l
), gb as (select grn_no, min(own_bid) bid from r where grn_no is not null and own_bid is not null group by 1),
   ib as (select inv_ref, min(own_bid) bid from r where inv_ref is not null and own_bid is not null group by 1),
   ig as (select inv_ref, min(grn_no) grn from r where inv_ref is not null and grn_no is not null group by 1)
select r.* exclude (own_bid), m.parent, m.primary_group,
  case
    when m.parent ilike '%Exchange Gain%' or r.ledger ilike 'Realized Exchange%' or r.ledger ilike 'Realised Exchange%' then 'FX'
    when lower(m.primary_group) = 'sales accounts' then 'REVENUE'
    when lower(m.primary_group) = 'direct incomes' then 'OTHER_DIRECT_INCOME'
    when lower(m.primary_group) = 'purchase accounts' then 'SUPPLIER_COST'
    when lower(m.primary_group) = 'direct expenses' then 'DIRECT_COST'
    when lower(m.primary_group) = 'indirect expenses' then 'OVERHEAD'
    when lower(m.primary_group) = 'indirect incomes' then 'OTHER_INCOME'
    when lower(m.primary_group) = 'duties & taxes' then 'TAX'
    when lower(m.primary_group) = 'sundry debtors' then 'DEBTOR'
    when lower(m.primary_group) = 'sundry creditors' then 'CREDITOR'
    when lower(m.primary_group) in ('bank accounts', 'cash-in-hand', 'bank od a/c') then 'BANK_CASH'
    when m.primary_group is null or m.primary_group = '' then 'UNMAPPED'
    else 'OTHER_BS' end as cls,
  coalesce(r.own_bid, gb.bid, ib.bid) as bid_no,
  coalesce('BID-' || coalesce(r.own_bid, gb.bid, ib.bid), r.grn_no, ig.grn) as booking_key,
  case when r.own_bid is not null then 'own BID' when gb.bid is not null then 'BID via GRN' when ib.bid is not null then 'BID via invoice ref'
       when r.grn_no is not null then 'GRN' when ig.grn is not null then 'GRN via invoice ref' end as key_source,
  case when r.vtype in ('Online Booking', 'Sales') then 'SALE'
       when r.vtype in ('Online Purchase', 'Purchase') then 'PURCHASE'
       when r.vtype in ('Hotel-CN', 'Hotel - CN', 'Credit Note') then 'CREDIT_NOTE'
       when r.vtype in ('Debit Note', 'Hotel-DN', 'Hotel - DN') and r.is_claim = 1 then 'SUPPLIER_CLAIM'
       when r.vtype in ('Debit Note', 'Hotel-DN', 'Hotel - DN') then 'DEBIT_NOTE'
       when r.vtype ilike 'Rebooking%' then 'REBOOKING'
       when r.vtype = 'Journal' then 'JOURNAL'
       when r.vtype ilike '%Forex%' then 'FOREX'
       else 'OTHER' end as vclass
from r
left join ledgers m on m.ledger = r.ledger
-- Speed: plain equality joins (hash joins). The order of preference lives in the coalesce() above, which gives the same keys as
-- joining each table only when the earlier ones found nothing - a join condition that reads an earlier join's result made
-- DuckDB loop over every pair of rows (over two minutes on a seven-month DMCC day book).
left join gb on gb.grn_no = r.grn_no
left join ib on ib.inv_ref = r.inv_ref
left join ig on ig.inv_ref = r.inv_ref;

create or replace temp table v_vouchers as
select guid, any_value(vdate) vdate, any_value(vtype) vtype, any_value(vclass) vclass, any_value(vno) vno, any_value(vref) vref,
  any_value(party) party, any_value(narration) narration, any_value(booking_key) booking_key, count(*) n_lines,
  sum(debit) total_dr, round(sum(amount), 2) net, min(src_row) src_row
from v_lines group by guid;

create or replace temp table v_booking_pl as
select booking_key,
  sum(case when cls='REVENUE' then amount else 0 end) revenue,
  sum(case when cls='OTHER_DIRECT_INCOME' then amount else 0 end) other_direct_income,
  sum(case when cls='SUPPLIER_COST' then amount else 0 end) supplier_cost,
  sum(case when cls='SUPPLIER_COST' and not (vclass='PURCHASE' and party ilike 'MST TRAVEL%') then amount else 0 end) supplier_cost_live,
  sum(case when cls='DIRECT_COST' then amount else 0 end) direct_cost,
  sum(case when cls='FX' then amount else 0 end) fx,
  sum(case when cls in ('REVENUE','OTHER_DIRECT_INCOME','SUPPLIER_COST','DIRECT_COST') then amount else 0 end) margin,
  count(distinct case when vclass='SALE' then guid end) n_sale,
  count(distinct case when vclass='PURCHASE' then guid end) n_purchase,
  count(distinct case when vclass='PURCHASE' and party not ilike 'MST TRAVEL%' then guid end) n_purchase_live,
  count(distinct case when vclass='SUPPLIER_CLAIM' then guid end) n_claim,
  sum(case when cls='DIRECT_COST' and vclass='JOURNAL' then amount else 0 end) journal_direct_cost,
  count(distinct case when vclass='CREDIT_NOTE' then guid end) n_cn,
  count(distinct case when vclass='DEBIT_NOTE' then guid end) n_dn,
  count(distinct case when vclass in ('JOURNAL','REBOOKING','OTHER','FOREX') then guid end) n_other,
  min(vdate) first_date, max(vdate) last_date,
  string_agg(distinct case when vclass in ('SALE','CREDIT_NOTE') then party end, '; ' order by case when vclass in ('SALE','CREDIT_NOTE') then party end) customer,
  string_agg(distinct case when vclass in ('PURCHASE','DEBIT_NOTE') then party end, '; ' order by case when vclass in ('PURCHASE','DEBIT_NOTE') then party end) supplier
from v_lines where booking_key is not null group by booking_key;

-- Booking references shown on every item of the report (meeting 04-Dec-2026: BID and supplier booking reference on every output,
-- a missing one flagged). The supplier confirmation is read with conf_of(), as in BC4 ("... GRN-2607-17791 BTS9RW" -> BTS9RW).
create or replace temp table booking_refs as
select booking_key, min(bid_no) bid, min(grn_no) grn,
  string_agg(distinct case when vclass='PURCHASE' then conf_of(vref, narration) end, ', ') sref
from v_lines where booking_key is not null group by 1;

-- Every booking number quoted in any narration of the whole file (not only the audit period), with the side of the voucher.
-- Used by BC1 / BC2 to show the trail of a booking outside its own entries (meeting 04-Dec-2026: search the cumulative period,
-- other references and journals before concluding that a purchase or a sale is missing). A bare 7-digit number is read as a BID.
create or replace temp table ref_tok as
with v as (select guid, any_value(vdate) vdate, any_value(vtype) vtype, any_value(vno) vno, any_value(narration) n from lines_all group by guid),
t as (select guid, vdate, vtype, vno, unnest(regexp_extract_all(n, 'GRN-[0-9]{4,6}-[0-9]+|BID-?[0-9]{5,9}|(?:^|[^0-9A-Za-z/.,-])[0-9]{7}(?:[^0-9]|$)')) t from v)
select distinct case when t like 'GRN%' then t else 'BID-'||regexp_extract(t, '([0-9]{5,9})', 1) end tok, guid, vdate, vtype, vno,
  case when vtype in ('Online Booking','Sales','Hotel-CN','Hotel - CN','Credit Note') then 'customer'
       when vtype in ('Online Purchase','Purchase','Debit Note','Hotel-DN','Hotel - DN') then 'supplier'
       when vtype in ('Receipt','Online Payment Agent') then 'receipt'
       when vtype = 'Payment' then 'payment' else 'journal' end side
from t;

create or replace temp table booking_tok as
select booking_key, 'BID-'||bid tok from booking_refs where bid is not null
union select booking_key, grn from booking_refs where grn is not null;

-- @check BC1 | ALL | Customer billed but no live supplier booking
-- Adapted: the check-in date is read with checkin_of() (the narration is "... 07-SEP-2026 12-SEP-2026 ..." or "...,09/Jul/26,11/Jul/26,...").
-- Meeting 04-Dec-2026: before saying a purchase is missing, search the whole file (not only the audit period), other references,
-- journals and payments. Every item opens with RESULT: the first of these that fits, so the reader knows where to look:
--   1 supplier refunded the booking in full, customer not credited     4 cost booked by journal or paid directly
--   2 supplier entry dated outside the audit period (timing)            5 refund in the period, purchase before the file starts
--   3 supplier entry under another booking reference                    6 card-fee or miscellaneous invoice, no hotel sale
--                                                                       7 no supplier trail anywhere in the file: check the portal
-- Bill allocations are not in the Tally export, so a payment is linked only when its narration quotes the booking.
with bk as (select b.* from v_booking_pl b
  where b.n_sale - b.n_cn > 0 and b.revenue > (select small_floor from thr) and -b.supplier_cost_live < 0.01*b.revenue),
fs as (select min(vdate) file_start from lines_all),
s as (select booking_key, min(checkin_of(narration)) checkin, any_value(guest_of(narration)) guest, any_value(guest_key(narration)) gk,
    string_agg(distinct case when cls='REVENUE' then ledger end, ', ') rev_leds,
    bool_and(cls<>'REVENUE' or regexp_matches(ledger, '(?i)misc|card|fee|convenience|service charge')) misc_only
  from v_lines where vclass='SALE' and booking_key in (select booking_key from bk) group by 1),
d as (select booking_key, min(vdate) dn_date,
    max(nullif(trim(regexp_extract(regexp_replace(narration,'\s+',' ','g'), '(?i)((as ?per|a ?s ?per|s per) .*)$', 1)),'')) dn_note
  from v_lines where vclass in ('DEBIT_NOTE','SUPPLIER_CLAIM') and booking_key in (select booking_key from bk) group by 1),
-- every voucher anywhere in the file that quotes the booking's GRN or BID, with its side and the booking it is filed under
tr as (select k.booking_key,
    count(distinct t.guid) filter (where t.vtype in ('Online Purchase','Purchase') and (t.vdate < p.period_start or t.vdate > p.period_end)) n_out,
    count(distinct t.guid) filter (where t.side='supplier' and t.vtype not in ('Online Purchase','Purchase') and (t.vdate < p.period_start or t.vdate > p.period_end)) n_dn_out,
    count(distinct t.guid) filter (where t.vtype in ('Online Purchase','Purchase') and t.vdate between p.period_start and p.period_end and coalesce(v.booking_key,'')<>k.booking_key) n_alt,
    count(distinct t.guid) filter (where t.side in ('journal','payment')) n_jv,
    string_agg(distinct t.vtype||' '||t.vno||' '||strftime(t.vdate,'%d-%m-%Y')||case when t.side='supplier' and v.booking_key is not null and v.booking_key<>k.booking_key then ' (filed under '||v.booking_key||')' else '' end, '; ')
      filter (where t.side in ('supplier','journal','payment') and (t.side<>'supplier' or t.vdate < p.period_start or t.vdate > p.period_end or coalesce(v.booking_key,'')<>k.booking_key)) lst
  from booking_tok k join ref_tok t using(tok) left join v_vouchers v on v.guid=t.guid cross join per p
  where k.booking_key in (select booking_key from bk) group by 1),
-- a purchase for the same guest and check-in filed under another booking (the supplier entry quoting a different reference)
-- (read from the whole file, so a part-of-file run also finds a purchase dated outside the chosen dates)
pg0 as (select guid, any_value(vno) vno, any_value(vdate) vdate, any_value(narration) n from lines_all
  where vtype in ('Online Purchase','Purchase') group by guid),
pg as (select guid, vno, vdate, guest_key(n) gk, checkin_of(n) ci,
    coalesce(nullif(regexp_extract(n, 'GRN-[0-9]{4,6}-[0-9]+'), ''), nullif(regexp_extract(n, 'BID-?[0-9]+'), ''), 'no booking number') pref
  from pg0 where guest_key(n) is not null),
gm as (select s.booking_key, count(distinct pg.guid) n_gm, string_agg(distinct 'purchase '||pg.vno||' '||strftime(pg.vdate,'%d-%m-%Y')||' filed under '||pg.pref, '; ') gm_lst
  from s join pg on pg.gk=s.gk and pg.ci=s.checkin
  where not exists (select 1 from v_vouchers vv where vv.guid = pg.guid and vv.booking_key = s.booking_key)
    and pg.pref <> s.booking_key and not exists (select 1 from booking_tok bt where bt.booking_key = s.booking_key and bt.tok = pg.pref) group by 1),
x as (select b.*, s.checkin, s.guest, s.rev_leds, coalesce(s.misc_only,false) misc_only, d.dn_date, d.dn_note,
    coalesce(tr.n_out,0) n_out, coalesce(tr.n_dn_out,0) n_dn_out, coalesce(tr.n_alt,0) n_alt, coalesce(tr.n_jv,0) n_jv, tr.lst, coalesce(gm.n_gm,0) n_gm, gm.gm_lst, fs.file_start
  from bk b left join s using(booking_key) left join d using(booking_key) left join tr using(booking_key) left join gm using(booking_key) cross join fs),
c as (select *, case
    when (n_purchase_live > 0 and n_dn + n_claim > 0) or (n_out > 0 and n_dn_out > 0) then 1
    when n_out > 0 then 2
    when n_alt > 0 or n_gm > 0 then 3
    when n_jv > 0 or journal_direct_cost < -0.005 then 4
    when n_dn + n_claim + n_dn_out > 0 then 5
    when misc_only then 6
    else 7 end k from x)
select first_date, 'Booking', booking_key, customer, supplier, booking_key, revenue,
  'RESULT: '||case k
    when 1 then 'Supplier refunded in full, customer not credited. Either the booking was non-refundable for the customer (the profit is real) or a credit note is owed to the customer (a liability missing from the books): check the customer''s cancellation terms on the portal.'||
      case when n_jv > 0 or journal_direct_cost < -0.005 then ' Journals or payments also quote this booking (see TRAIL) - check whether it was rebooked or the refund passed on that way before raising a credit note.'
           when n_out > 0 or n_alt > 0 or n_gm > 0 then ' Other supplier entries for this stay exist (see TRAIL) - check whether it was bought again elsewhere.' else '' end
    when 2 then 'Supplier entry found outside the audit period - likely timing, not a missing purchase. Confirm the entry belongs to this stay.'
    when 3 then 'Supplier entry found under another booking reference - likely a reference error, not a missing purchase. Correct the reference so sale and cost meet.'
    when 4 then 'Journals or payments quoting this booking change its supplier cost - a refund taken by journal instead of a debit note, or a cost paid directly. Check what the entry is and that the customer side follows it.'
    when 5 then 'Supplier refund (debit note) found, but no purchase for it anywhere in the file. '||
      case when grn_month(booking_key) < file_start then 'The booking dates from '||strftime(grn_month(booking_key),'%b-%Y')||', before the file starts ('||strftime(file_start,'%d-%m-%Y')||'): check the original purchase in the earlier books.'
           when grn_month(booking_key) is null then 'If it was bought before '||strftime(file_start,'%d-%m-%Y')||' check the earlier books; otherwise check the portal and the supplier statement.'
           else 'The booking was made in the file''s own period, so the purchase should be here: check the portal and the supplier statement - a refund was received for a stay never recorded as bought.' end
    when 6 then 'Only a card-fee or miscellaneous invoice ('||coalesce(rev_leds,'')||') - no hotel sale or purchase in the file under this number. Find the hotel booking on the portal and confirm it is billed and bought.'
    else 'No supplier entry anywhere in the file (searched '||strftime(file_start,'%d-%m-%Y')||' onwards by GRN, BID, guest and check-in). Check the portal: a missing purchase means the cost and the supplier liability are left out.' end||
  ' | Net sales '||round(revenue,2)||'; supplier cost left '||case when supplier_cost_live < -0.005 then round(-supplier_cost_live,2)||'' else 'none' end||
  case when supplier_cost_live > 0.5 then ' (the supplier side is a net credit of '||round(supplier_cost_live,2)||': more was reversed or claimed back than was bought in the period)' else '' end||
  ' (MST rebooking fees not counted). In the period: invoices '||n_sale||', credit notes '||n_cn||', supplier bookings '||n_purchase_live||', debit notes '||n_dn||', disputed-credit claims '||n_claim||'.'||
  coalesce(' Guest '||guest||'.','')||coalesce(' Check-in '||strftime(checkin,'%d-%m-%Y')||'.','')||
  case when dn_date is null then '' else ' Supplier debit note '||strftime(dn_date,'%d-%m-%Y')||
    case when checkin is null then '' when dn_date < checkin then ', before check-in: a cancellation before the stay' else ', on or after check-in: a no-show or a refund after the stay began' end||'.'||
    coalesce(' Note: "'||left(dn_note,70)||'".','') end||
  case when n_out > 0 then ' TRAIL: '||n_out||' supplier booking'||case when n_out=1 then '' else 's' end||' dated outside the period.' else '' end||
  case when n_dn_out > 0 then ' TRAIL: '||n_dn_out||' supplier debit note'||case when n_dn_out=1 then '' else 's' end||' or claim'||case when n_dn_out=1 then '' else 's' end||' dated outside the period.' else '' end||
  case when n_alt > 0 then ' TRAIL: '||n_alt||' supplier entr'||case when n_alt=1 then 'y' else 'ies' end||' quote this booking but are filed under another.' else '' end||
  case when n_gm > 0 then ' TRAIL: same guest and check-in on '||gm_lst||'.' else '' end||
  case when n_jv > 0 then ' TRAIL: '||n_jv||' journal or payment entr'||case when n_jv=1 then 'y' else 'ies' end||' quote this booking.' else '' end||
  case when journal_direct_cost < -0.005 then ' Direct cost booked by journal: '||round(-journal_direct_cost,2)||'.' else '' end||
  coalesce(' See: '||left(lst,220)||'.','')
from c;

-- @check BC2 | ALL | Supplier booking live but no live customer invoice
with tr as (select k.booking_key,
    count(distinct t.guid) filter (where t.side='customer' and (t.vdate < p.period_start or t.vdate > p.period_end)) n_out,
    count(distinct t.guid) filter (where t.side in ('journal','receipt')) n_jv,
    string_agg(distinct t.vtype||' '||t.vno||' '||strftime(t.vdate,'%d-%m-%Y'), '; ')
      filter (where (t.side='customer' and (t.vdate < p.period_start or t.vdate > p.period_end)) or t.side in ('journal','receipt')) lst
  from booking_tok k join ref_tok t using(tok) cross join per p group by 1)
select first_date, 'Booking', booking_key, customer, supplier, booking_key, supplier_cost_live,
  'Net supplier cost (excluding MST rebooking fee) '||round(supplier_cost_live,2)||', net sales '||round(revenue,2)||
  ' (supplier bookings '||n_purchase_live||', debit notes '||n_dn||', disputed-credit claims '||n_claim||', invoices '||n_sale||', credit notes '||n_cn||').'||
  case when coalesce(tr.n_out,0) > 0 then ' TRAIL: '||tr.n_out||' customer invoice or credit note for this booking dated outside the audit period - likely timing, not missing revenue.' else '' end||
  case when coalesce(tr.n_jv,0) > 0 then ' TRAIL: '||tr.n_jv||' journal or receipt entr'||case when tr.n_jv=1 then 'y' else 'ies' end||' quote this booking - the sale may be under another reference.' else '' end||
  coalesce(' See: '||left(tr.lst,200)||'.','')
from v_booking_pl left join tr using(booking_key)
where n_purchase_live - n_dn > 0 and -supplier_cost_live > (select small_floor from thr) and revenue < 0.01*(-supplier_cost_live);

-- @check BC3 | ALL | A cancellation recorded on one side only
with b as (select p.*, t.small_floor fl from v_booking_pl p cross join thr t),
-- where the booking stands over the whole file, not only the period: a cancellation whose other side is dated in another month is
-- timing, and an invoice left standing after the supplier refunded in full is the F01 case whatever month the invoice is dated
wf as (select k.booking_key,
    sum(case when lower(m.primary_group)='sales accounts' then l.amount else 0 end) rev_all,
    sum(case when lower(m.primary_group)='purchase accounts' then l.amount else 0 end) cost_all
  from booking_tok k join (select distinct tok, guid from ref_tok) t using(tok) join lines_all l on l.guid=t.guid join ledgers m on m.ledger=l.ledger group by 1)
select first_date, 'Booking', booking_key, customer, supplier, booking_key, revenue+supplier_cost,
  case when wf.booking_key is null then ''
       when abs(wf.rev_all)<=fl and abs(wf.cost_all)<=fl then 'RESULT: Over the whole file both sides are cancelled (the other side is dated outside the period): timing, nothing to do. '
       when wf.rev_all>fl and -wf.cost_all < 0.01*wf.rev_all then 'RESULT: Over the whole file the customer invoice of '||round(wf.rev_all,2)||' still stands and the supplier has refunded in full, with no credit note up to '||strftime((select max(vdate) from lines_all),'%d-%m-%Y')||': the same case as "Billed-no supplier". Check the customer''s cancellation terms; a credit note may be owed. '
       else '' end||
  case when n_cn>0 and revenue<=fl and -supplier_cost>fl then 'Customer cancelled ('||n_cn||' credit note), but supplier cost of '||round(-supplier_cost,2)||' is still live'
       when n_cn>0 and n_sale>0 and revenue>fl and n_dn+n_claim=0 then 'Customer partly refunded ('||n_cn||' credit note), nothing recovered from the supplier'
       when n_sale=0 and n_purchase=0 and n_cn>0 then 'Only a customer credit note in the period ('||round(revenue,2)||'); no supplier debit note in the period'
       else 'Only a supplier debit note or claim in the period ('||round(supplier_cost,2)||'); no customer credit note in the period' end
from b left join wf using(booking_key) where (
     (n_cn>0 and revenue<=fl and -supplier_cost>fl)
  or (n_cn>0 and n_sale>0 and revenue>fl and n_dn+n_claim=0)
  or (n_sale=0 and n_purchase=0 and n_cn>0 and n_dn+n_claim=0 and abs(revenue)>fl)
  or (n_sale=0 and n_purchase=0 and n_cn=0 and n_dn+n_claim>0 and abs(supplier_cost)>fl))
  and not (n_sale - n_cn > 0 and revenue > fl and -supplier_cost_live < 0.01*revenue)
  and not (n_purchase_live - n_dn > 0 and -supplier_cost_live > fl and revenue < 0.01*(-supplier_cost_live));

-- @check BC4 | ALL | Same supplier confirmation on more than one live booking
-- Adapted: the supplier confirmation is read with conf_of(): the voucher reference where the day book has one, otherwise the last
-- word of the purchase narration that is not one of our own numbers (DMCC writes "... GRN-2607-17791 BTS9RW").
-- Meeting 04-Dec-2026: a package, a cancellation or a rebooking can share one confirmation, but a genuine duplicate purchase must
-- not be dropped. So no group is filtered away: every booking of every shared confirmation is listed, and the group is classed
--   possible duplicate purchase  two bookings still carry cost with the same supplier and check-in and costs within 10%
--                                (same guest, or a guest the narration does not give)
--   package                      supplier cost live on several bookings, same supplier and check-in, different guests (rooms)
--   different stay dates         one confirmation on different check-ins (an amended stay, or a confirmation typed wrongly)
--   add-on                       several live, but different suppliers or clearly different costs
--   rebooking / amendment        at most one booking still carries cost: the others were cancelled or refunded
-- One row per booking; the amount is the supplier cost still on that booking (the money paid twice if it is a duplicate).
-- Purchases are read from the whole file, so on a part-of-file run a confirmation shared with a booking outside the chosen dates is
-- still found; only bookings inside the chosen dates are listed. A booking outside the dates shows its purchase amount (its
-- cancellations are not checked) and is named in the group's list.
with v0 as (select a.guid, any_value(a.vdate) vdate, any_value(a.vtype) vtype, any_value(a.vno) vno, any_value(a.party) party, any_value(a.narration) narration,
    coalesce(any_value(vv.booking_key), any_value(coalesce(nullif(regexp_extract(a.narration, 'GRN-[0-9]{4,6}-[0-9]+'), ''),
      nullif('BID-'||regexp_extract(a.narration, 'BID-?([0-9]{5,9})', 1), 'BID-')))) booking_key,
    conf_of(any_value(a.vref), any_value(a.narration)) conf, bool_or(vv.guid is not null) inper,
    -sum(case when lower(m.primary_group) = 'purchase accounts' then a.amount else 0 end) pcost
  from lines_all a left join v_vouchers vv on vv.guid = a.guid left join ledgers m on m.ledger = a.ledger
  where a.vtype in ('Online Purchase','Purchase') group by a.guid),
p as (select conf from v0 where booking_key is not null and length(conf) >= 5 group by 1 having count(distinct booking_key) > 1 and bool_or(inper)),
b as (select v0.conf, v0.booking_key, min(v0.vdate) vdate, any_value(v0.vtype) vtype, string_agg(distinct v0.vno, ', ') vno,
    string_agg(distinct v0.party, '; ') sup, any_value(guest_of(v0.narration)) guest, any_value(guest_key(v0.narration)) gk,
    min(checkin_of(v0.narration)) ci, bool_or(v0.inper) inper, sum(v0.pcost) pcost
  from v0 join p using(conf) where v0.booking_key is not null group by 1, 2),
b2 as (select b.*, coalesce(l.customer, '(outside the chosen dates)') customer,
    case when l.booking_key is null then b.pcost else -l.supplier_cost_live end scost, coalesce(l.revenue, 0) revenue,
    coalesce(l.n_sale, 0) n_sale, coalesce(l.n_cn, 0) n_cn, coalesce(l.n_dn + l.n_claim, 0) n_dn,
    coalesce(l.n_cn > 0 and l.revenue <= t.small_floor, false) cust_cancel,
    case when l.booking_key is null then b.pcost <= 0.5 else l.supplier_cost_live > -0.5 end sup_gone, l.booking_key is null outside
  from b left join v_booking_pl l using(booking_key) cross join thr t),
grp as (select conf, count(*) nb, count(*) filter (where not sup_gone) n_live,
    count(distinct gk) filter (where not sup_gone) ng_live, count(distinct ci) filter (where not sup_gone) nc_live,
    count(distinct ci) nc, count(gk) filter (where not sup_gone) - count(distinct gk) filter (where not sup_gone) dup_guest,
    count(*) filter (where not sup_gone and gk is null) no_guest,
    string_agg(booking_key||' ('||coalesce(customer,'no customer')||', '||coalesce(guest,'guest ?')||', check-in '||coalesce(strftime(ci,'%d-%m-%Y'),'?')||
      ', supplier cost '||(round(scost,2) + 0.0)||', sales '||(round(revenue,2) + 0.0)||
      case when cust_cancel then ', cancelled for the customer' when n_cn > 0 then ', credit note' else '' end||
      case when sup_gone then ', no supplier cost left' when n_dn > 0 then ', debit note' else '' end||
      case when outside then ', outside the chosen dates: purchase amount, cancellations not checked' else '' end||')', '; ' order by booking_key) lst
  from b2 group by 1),
-- pairs of bookings in a group that both still carry supplier cost: a duplicate needs the same supplier, the same check-in (a missing
-- check-in is unknown, not equal) and costs within 10%; the same guest makes it likely, an unknown guest leaves it open
pr as (select a.conf,
    max(case when a.sup = b.sup and a.ci = b.ci and abs(a.scost - b.scost) <= 0.1*greatest(a.scost, b.scost) and a.gk = b.gk then 1 else 0 end) p_dup,
    max(case when a.sup = b.sup and a.ci = b.ci and abs(a.scost - b.scost) <= 0.1*greatest(a.scost, b.scost) and (a.gk is null or b.gk is null) then 1 else 0 end) p_dupu,
    max(case when a.sup = b.sup and a.ci = b.ci and a.gk <> b.gk then 1 else 0 end) p_pkg,
    max(case when a.ci <> b.ci then 1 else 0 end) p_dates
  from b2 a join b2 b on a.conf = b.conf and a.booking_key < b.booking_key where not a.sup_gone and not b.sup_gone group by 1),
c as (select g.*, case
    when p_dup = 1 then 'POSSIBLE DUPLICATE PURCHASE: supplier cost is live on '||n_live||' bookings with the same supplier, guest and check-in and about the same cost. Check the supplier portal: if it is one stay, claim the second payment back.'
    when p_dupu = 1 then 'POSSIBLE DUPLICATE PURCHASE: supplier cost is live on '||n_live||' bookings with the same supplier and check-in and about the same cost; the guest is not in the narration, so a package cannot be told apart. Check the supplier portal: one stay paid twice, or several rooms.'
    when p_pkg = 1 then 'Package: supplier cost is live on '||n_live||' bookings with different guests and the same check-in - likely several rooms under one supplier confirmation. Confirm on the portal that the supplier booking covers all of them.'
    when p_dates = 1 then 'Different stay dates under one confirmation ('||nc||' check-in dates) with supplier cost live on '||n_live||' bookings - an amended stay or a confirmation typed wrongly. Check the portal; correct the reference if it is a typing error.'
    when n_live >= 2 then 'Supplier cost is live on '||n_live||' bookings, but with different suppliers or clearly different costs (or no stay dates to compare) - likely an add-on or extra service under the same confirmation. Check the portal that each is a separate charge.'
    when n_live = 0 then 'Rebooking or amendment: none of the '||nb||' bookings still carries supplier cost - all were cancelled or refunded. Low risk - confirm the refunds were received.'
    else 'Rebooking or amendment: only one of the '||nb||' bookings still carries supplier cost; the others were cancelled or refunded. Low risk - confirm the refund of the cancelled booking was received.' end cls,
    case when p_dup = 1 or p_dupu = 1 then 1 when p_pkg = 1 then 2 when n_live >= 2 then 3 else 4 end k
  from grp g left join pr using(conf))
select b2.vdate, b2.vtype, b2.vno, b2.sup, b2.conf, b2.booking_key, round(b2.scost, 2) + 0.0,
  'RESULT: '||c.cls||' | Confirmation '||b2.conf||' on '||c.nb||' bookings: '||c.lst||'.'
from b2 join c using(conf)
where not b2.outside
order by c.k, b2.conf, b2.booking_key;

-- @check BP1 | ALL | Loss-making bookings
with d as (select booking_key, string_agg(ledger||' '||round(s,2), '; ' order by s) costs from
  (select booking_key, ledger, sum(amount) s from v_lines where booking_key is not null and cls in ('DIRECT_COST','OTHER_DIRECT_INCOME') group by 1,2 having abs(sum(amount))>=0.5) group by 1),
k as (select booking_key, sum(amount) bk from v_lines where booking_key is not null and ledger ilike 'Booking.com comm sharing' group by 1),
b as (select p.*, coalesce(k.bk,0) bk from v_booking_pl p left join k using(booking_key) where p.margin < -0.5 and p.revenue > 0 and p.supplier_cost < -0.005)
select b.first_date, 'Booking', b.booking_key, b.customer, b.supplier, b.booking_key, b.margin,
  'Sales '||round(b.revenue,2)||', supplier cost '||round(b.supplier_cost,2)||coalesce(', other items: '||d.costs,'')||
  case when b.journal_direct_cost<0 then '. Of these, '||round(-b.journal_direct_cost,2)||' was passed by journal entry (see ledger names above): confirm the basis and who approved it' else '' end
from b left join d using(booking_key) where not (b.bk < 0 and b.margin - b.bk >= -0.5)
union all
select max(first_date), 'Customer total', '('||count(*)||' bookings)', customer, 'Booking.com comm sharing', null, round(sum(margin),2),
  count(*)||' Booking.com bookings of this customer show a loss of '||round(-sum(margin),2)||' in total, only because commission of '||round(-sum(bk),2)||
  ' was passed on to the customer (sales '||round(sum(revenue),2)||'). Without the commission passed on they earn '||round(sum(margin-bk),2)||
  '. The commission Booking.com pays is booked once a month in total (see BK1), so these are not losses booking by booking.'
from b where bk < 0 and margin - bk >= -0.5 group by customer;

-- @check BP2 | ALL | Margin above the high-margin limit
with ro as (select booking_key, sum(amount) ro from v_lines where ledger ilike 'round off' and booking_key is not null group by 1)
select b.first_date, 'Booking', b.booking_key, b.customer, b.supplier, b.booking_key, b.margin,
  'Margin '||round(100*b.margin/b.revenue,2)||'% on sales '||round(b.revenue,2)||'; supplier cost left '||round(-b.supplier_cost,2)||
  ' (supplier bookings '||b.n_purchase||', supplier debit notes '||b.n_dn||', customer credit notes '||b.n_cn||')'
from v_booking_pl b cross join thr t left join ro using(booking_key)
where b.revenue > t.small_floor and b.supplier_cost < -0.005 and b.margin/b.revenue > t.high_margin_pct/100.0
  and (b.margin - coalesce(ro.ro,0))/b.revenue > t.high_margin_pct/100.0
  and not (b.n_sale - b.n_cn > 0 and -b.supplier_cost_live < 0.01*b.revenue);

-- @check BP3 | ALL | Trading income or cost with no booking reference
select vdate, vtype, vno, party, ledger, null, amount, 'No GRN / BID / invoice reference in the narration' from v_lines
where booking_key is null and cls in ('REVENUE','OTHER_DIRECT_INCOME','SUPPLIER_COST','DIRECT_COST') and abs(amount) >= 1
  and not regexp_matches(ledger, '(?i)deposit discount|bank charges|gateway')
  and not regexp_matches(narration, '(?i)\bManual\b.*\bCC\b|GATEWAY EBZ|\bCC - ')
  and not (regexp_matches(party, '(?i)grn ?connect') and regexp_matches(narration, '(?i)platform usage|business support'));

-- @check BK1 | ALL | Booking.com commission passed on vs received
select max(vdate), 'Ledger total', ledger, null, ledger, null, sum(amount),
  case when ledger ilike '%sharing%' then 'Commission passed on to agents in the period ('||count(*)||' entries).'||
         case when (select count(*) from v_lines where ledger ilike 'COMMISSION R%Booking%'
                    or (vclass='SALE' and narration ilike '%commission%' and (regexp_matches(narration, '(?i)booking ?\. ?com') or party ilike 'booking_dot_com%'))) = 0
              then ' No commission received from Booking.com is booked in the period, so the total of this sheet is the amount passed on, not a net result. Compare it with the next commission receipt or invoice.' else '' end
       else 'Commission received from Booking.com in the period ('||count(*)||' entries)' end
from v_lines where ledger ilike 'Booking.com comm sharing' or ledger ilike 'COMMISSION R%Booking%' group by ledger
union all
select max(vdate), 'Invoice', string_agg(vno, ', ' order by vno), any_value(party), ledger, null, sum(amount),
  'Commission invoiced to Booking.com in the period ('||count(*)||' invoice), booked to '||ledger
from v_lines where cls in ('REVENUE','OTHER_DIRECT_INCOME','OTHER_INCOME') and vclass='SALE' and narration ilike '%commission%'
  and (regexp_matches(narration, '(?i)booking ?\. ?com') or party ilike 'booking_dot_com%') and not (ledger ilike 'COMMISSION R%Booking%') group by ledger
union all
-- Month by month (meeting 04-Dec-2026): commission is received in one monthly total and passed on booking by booking, on check-out or
-- cancellation dates, so a single month can be negative from timing alone. The cumulative net over the period is what matters.
-- No amount on these rows: they re-state the totals above by month.
select m, 'Month', strftime(m,'%b-%Y'), null, 'Booking.com commission by month', null, null,
  'Received '||round(rec,2)||', passed on '||round(-pas,2)||', net '||round(rec+pas,2)||'. Cumulative net from the start of the period: '||
  round(sum(rec+pas) over (order by m),2)||case when sum(rec+pas) over (order by m) < 0 then ' (more passed on than received so far)' else '' end||'.'
from (select last_day(vdate) m,
        sum(case when not (ledger ilike '%sharing%') then amount else 0 end) rec,
        sum(case when ledger ilike '%sharing%' then amount else 0 end) pas
      from v_lines where ledger ilike 'Booking.com comm sharing' or ledger ilike 'COMMISSION R%Booking%'
         or (cls in ('REVENUE','OTHER_DIRECT_INCOME','OTHER_INCOME') and vclass='SALE' and narration ilike '%commission%'
             and (regexp_matches(narration, '(?i)booking ?\. ?com') or party ilike 'booking_dot_com%'))
      group by 1) x;

-- @check NS1 | ALL | Missing numbers in customer invoice, credit note and debit note series
-- Adapted: DMCC numbers its own series "INV2627DMCC/10248", "CN2627DMCC/290", "DN/2627/DMCC/375" (no "PUR/" purchase series is tested).
-- A series written with leading zeros ("CN/26-27/INTL/003049") is shown with them, so the number can be searched in Tally as it is.
with s as (select vtype, regexp_extract(vno,'^(.*?)([0-9]+)$',1) pfx, try_cast(regexp_extract(vno,'([0-9]+)$',1) as bigint) n,
    length(regexp_extract(vno,'([0-9]+)$',1)) w
  from v_vouchers where vclass in ('SALE','CREDIT_NOTE','DEBIT_NOTE') and vno not like 'PUR/%'),
r as (select vtype, pfx, min(n) lo, max(n) hi, case when min(w)=max(w) then max(w) else 0 end w, count(distinct n) used
  from s where n is not null and pfx like '%/%' group by all having count(*)>=4 and max(n)-min(n) < 5*count(distinct n)+1000),
g as (select r.vtype, r.pfx, r.w, r.lo, r.hi, r.used, x.n from r, range(r.lo, r.hi+1) x(n)),
m as (select g.vtype, g.pfx, g.w, g.lo, g.hi, g.used, g.n, g.n - row_number() over (partition by g.vtype, g.pfx order by g.n) grp
  from g left join s on s.pfx=g.pfx and s.n=g.n and s.vtype=g.vtype where s.n is null),
q as (select vtype, pfx, count(*) miss, any_value(hi)-any_value(lo)+1 span from m group by vtype, pfx),
-- the missing numbers are looked up in the whole file (any date, any voucher type) so the reader does not have to
e as (select m.vtype, m.pfx, count(distinct m.n) found from m join (select distinct vno from lines_all) a on a.vno = m.pfx||padn(m.n, m.w) group by 1, 2),
sparse as (select q.vtype, q.pfx from q where q.miss >= 20 and q.miss > 0.2*q.span)
select vdate, vtype, vno, party, ledger, bk, amount, detail from (
select null vdate, m.vtype, m.pfx||padn(min(m.n), any_value(m.w))||
    case when count(*)>1 then ' to '||m.pfx||padn(max(m.n), any_value(m.w)) else '' end vno, null party, null ledger, null bk, null amount,
  count(*)||case when count(*)=1 then ' number' else ' numbers in a row' end||' missing in series '||m.pfx||'. The period uses '||any_value(m.used)||' numbers of this series, from '||
    padn(any_value(m.lo), any_value(m.w))||' to '||padn(any_value(m.hi), any_value(m.w))||
    '. Look the number up in Tally without a date filter: it may be dated outside the period.' detail, m.pfx o1, min(m.n) o2
from m where (m.vtype, m.pfx) not in (select vtype, pfx from sparse) group by m.vtype, m.pfx, m.grp
union all
select null, q.vtype, q.pfx||padn(any_value(m.lo), any_value(m.w))||' to '||q.pfx||padn(any_value(m.hi), any_value(m.w)), null, null, null, null,
  'RESULT: '||q.miss||' of the '||q.span||' numbers of series '||q.pfx||' between the first and the last used in the period are not in the books (the period uses '||any_value(m.used)||
  '). '||case when coalesce(any_value(e.found),0)=0 then 'None of them is anywhere in the file under any date or voucher type'
              else any_value(e.found)||' of them are in the file under another date or voucher type' end||
  ' (file searched up to '||strftime((select max(vdate) from lines_all),'%d-%m-%Y')||'). So many gaps cannot be a few deleted vouchers. '||
  'Ask what uses those numbers and get the portal''s register for the series.', q.pfx, 0
from q join m using(vtype, pfx) left join e using(vtype, pfx) where (q.vtype, q.pfx) in (select vtype, pfx from sparse) group by q.vtype, q.pfx, q.miss, q.span
) order by vtype, o1, o2;

-- @check NS2 | ALL | Same voucher number used twice within a voucher type
select vdate, vtype, vno, party, null, booking_key, total_dr, 'Voucher number appears '||cnt||' times'
from (select *, count(*) over (partition by vtype, vno) cnt from v_vouchers where coalesce(trim(vno),'')<>'') where cnt > 1;

-- @check SD1 | ALL | Check-in date far outside the audit period
with d as (select guid, any_value(vdate) vdate, any_value(vtype) vtype, any_value(vno) vno, any_value(party) party, any_value(booking_key) bk,
  any_value(narration) narr from v_lines where vclass in ('SALE','PURCHASE','CREDIT_NOTE','DEBIT_NOTE') group by 1),
x as (select *, checkin_of(narr) ci from d)
select vdate, vtype, vno, party, null, bk, null, 'Check-in '||strftime(ci,'%d-%m-%Y')||' outside the expected range ('||
  strftime(p.period_start - to_months(t.sd1_months_back),'%d-%m-%Y')||' to '||strftime(last_day(date_trunc('month', p.period_end) + to_months(t.sd1_months_ahead)),'%d-%m-%Y')||')'
from x, per p, thr t where ci is not null
  and (ci < p.period_start - to_months(t.sd1_months_back) or ci > last_day(date_trunc('month', p.period_end) + to_months(t.sd1_months_ahead)));

-- @check JV1 | ALL | Large journals picked for review
with j as (select l.guid, any_value(l.vdate) vdate, any_value(l.vtype) vtype, any_value(l.vno) vno, any_value(l.party) party, any_value(l.booking_key) bk,
    any_value(l.narration) narr, sum(l.debit) total_dr,
    max(case when l.cls in ('REVENUE','OTHER_DIRECT_INCOME','SUPPLIER_COST','DIRECT_COST','OVERHEAD','OTHER_INCOME','FX') then 1 else 0 end) pl,
    string_agg(distinct l.ledger, ' | ' order by l.ledger) leds
  from v_lines l where l.vclass='JOURNAL' group by l.guid),
f as (select j.*, t.journal_pick,
    case when trim(j.narr)='' then 1 else 0 end f_narr,
    case when j.pl=1 and day(j.vdate) >= day(last_day(j.vdate))-2 then 1 else 0 end f_end,
    case when round(j.total_dr,2) = round(j.total_dr/(t.journal_min/10))*(t.journal_min/10) then 1 else 0 end f_round
  from j cross join thr t where j.total_dr >= t.journal_min and j.guid not in (select guid from staff_voucher)),
p as (select *, row_number() over (order by f_narr+f_end+f_round desc, total_dr desc) rn from f where f_narr+f_end+f_round > 0)
select vdate, vtype, vno, party, left(leds,200), bk, round(total_dr,2),
  'Warning signs: '||concat_ws('; ', case when f_narr=1 then 'no narration' end, case when f_end=1 then 'posted to income or expense in the last three days of the month' end, case when f_round=1 then 'round amount' end)||
  '. Narration: '||coalesce(nullif(left(regexp_replace(narr,'\s+',' ','g'),200),''),'(none)')
from p where rn <= journal_pick;

-- @check JV2 | ALL | Journals with no narration
select vdate, vtype, vno, party, null, booking_key, total_dr, 'No narration'
from v_vouchers where vclass='JOURNAL' and trim(narration)='';

-- @check JV3 | ALL | Journals posted on the last three days of the month to P&L ledgers
select l.vdate, l.vtype, l.vno, l.party, l.ledger, l.booking_key, l.amount, 'Narration: '||coalesce(nullif(l.narration,''),'(none)')
from v_lines l cross join thr t where l.vclass='JOURNAL' and day(l.vdate) >= day(last_day(l.vdate))-2
  and l.cls in ('REVENUE','OTHER_DIRECT_INCOME','SUPPLIER_COST','DIRECT_COST','OVERHEAD','OTHER_INCOME','FX') and abs(l.amount) >= t.journal_min/10;

-- @check JV4 | ALL | Same amount to the same ledger in two journals within 7 days
-- one row per journal and ledger, at the net amount the journal puts on that ledger (two legs on one ledger are netted)
with j as (select l.guid, any_value(l.vdate) vdate, any_value(l.vtype) vtype, any_value(l.vno) vno, any_value(l.party) party, l.ledger,
    any_value(l.booking_key) booking_key, round(sum(l.amount), 2) amount, any_value(l.narration) narration, any_value(l.fx_ccy) fx_ccy
  from v_lines l where l.vclass='JOURNAL' and l.cls not in ('TAX','BANK_CASH') group by l.guid, l.ledger
  having abs(sum(l.amount)) >= (select journal_min from thr)/10),
p as (select a.vdate, b.vdate vdb, a.vtype, a.party, a.fx_ccy ccy, a.booking_key, a.guid ga, b.guid gb, a.vno va, b.vno vb, a.amount, a.ledger, a.narration na, b.narration nb
  from j a join j b on a.ledger=b.ledger and a.amount=b.amount and a.guid<>b.guid and (a.vdate < b.vdate or (a.vdate = b.vdate and a.vno < b.vno)) and abs(datediff('day',a.vdate,b.vdate))<=7
  and coalesce(a.booking_key,'none')=coalesce(b.booking_key,'none') and a.party=b.party and a.fx_ccy=b.fx_ccy),
x as (select *,
  list_filter(list_distinct(regexp_extract_all(na,'[0-9]{1,2}[./][0-9]{1,2}[./][0-9]{2,4}|[A-Za-z0-9-]{6,}')), lambda z: regexp_matches(z,'[0-9]') and (regexp_matches(z,'[A-Za-z./]') or length(z)>=8)) ia,
  list_filter(list_distinct(regexp_extract_all(nb,'[0-9]{1,2}[./][0-9]{1,2}[./][0-9]{2,4}|[A-Za-z0-9-]{6,}')), lambda z: regexp_matches(z,'[0-9]') and (regexp_matches(z,'[A-Za-z./]') or length(z)>=8)) ib from p),
y as (select *, len(list_filter(ia, lambda z: not list_contains(ib,z)))>0 and len(list_filter(ib, lambda z: not list_contains(ia,z)))>0 diff_ids from x),
z as (select *, row_number() over (partition by ga, gb order by amount desc, ledger) rn,
  string_agg(ledger||' '||round(amount,2), '; ') over (partition by ga, gb order by amount desc, ledger rows between unbounded preceding and unbounded following) legs
  from y where not diff_ids),
-- Meeting 04-Dec-2026: equal amounts alone do not prove a duplicate. Each pair gets a match profile (party, booking, currency,
-- voucher references, narration, shared references, a credit card) and the settlement evidence: a later entry that reverses
-- one of the two (same ledger and party, opposite amount).
zr as (select z.*, list_filter(ia, lambda q: list_contains(ib, q) and not regexp_matches(q, '^[0-9]{1,2}[-./][0-9]{1,2}[-./][0-9]{2,4}$')) shared,
    regexp_matches(na||' '||nb, '[0-9]{4,6}X{4,}[0-9]{4}') card,
    list_distinct(list_transform(regexp_extract_all(upper(na), '\b(JAN|FEB|MAR|APR|MAY|JUN|JUL|AUG|SEP|OCT|NOV|DEC)[A-Z]*\b', 1), lambda q: left(q, 3))) ma,
    list_distinct(list_transform(regexp_extract_all(upper(nb), '\b(JAN|FEB|MAR|APR|MAY|JUN|JUL|AUG|SEP|OCT|NOV|DEC)[A-Z]*\b', 1), lambda q: left(q, 3))) mb,
    (select string_agg(r.vtype||' '||r.vno||' '||strftime(r.vdate,'%d-%m-%Y'), '; ') from lines_all r
       where r.ledger=z.ledger and r.party=z.party and r.amount = -z.amount and r.vdate >= z.vdate and r.guid not in (z.ga, z.gb)
         and r.vtype in ('Journal','Credit Note','Debit Note','Hotel-CN','Hotel - CN','Hotel-DN','Hotel - DN')) rev
  from z where rn=1
    and not exists (select 1 from (select unnest(regexp_extract_all(replace(z.na,',',''),'[0-9]+\.[0-9]{1,2}')) v) n, (values (2),(3),(4),(5)) k(m)
                    where abs(try_cast(n.v as double) - k.m*abs(z.amount)) <= 0.05)),
-- one row per extra copy: five identical journals give four rows (each later copy against the first), not ten pairs
zs as (select *, row_number() over (partition by gb order by vdate, va) rn2 from zr),
jr as (select vdb d_out, vtype, vb v_out, party, ledger, booking_key, abs(amount) amt,
  'RESULT: '||case
     when rev is not null then 'Reversed later - one of the two was taken back by '||left(rev,120)||'. Likely corrected; confirm the reversal is for this entry.'
     when trim(na)<>'' and regexp_replace(na,'\s+',' ','g') = regexp_replace(nb,'\s+',' ','g') then 'STRONG: identical narrations'||case when len(shared)>0 then ' and references ('||array_to_string(shared[1:3], ', ')||')' else '' end||case when card then ' on a credit-card settlement' else '' end||' - most likely the same entry made twice. Ask for the settlement or bank evidence of each.'
     when len(ma) > 0 and len(mb) > 0 and len(list_filter(ma, lambda q: list_contains(mb, q))) = 0 then 'LOW: the narrations name different months ('||array_to_string(ma, ', ')||' / '||array_to_string(mb, ', ')||') - likely a recurring monthly entry, not a duplicate. Confirm both months are due.'
     when len(shared) > 0 then 'STRONG: both quote '||array_to_string(shared[1:3], ', ')||case when card then ' (credit-card settlement)' else '' end||' - the same transaction recorded in two vouchers. Ask for the settlement evidence of each.'
     when len(ia) = 0 and len(ib) = 0 then 'WEAK: neither narration quotes a reference, so the purpose cannot be compared. Ask for the supporting of both.'
     else 'MEDIUM: only one of the two quotes a reference - cannot tell if they are the same transaction. Ask for the supporting of both.' end||
  ' | Same amount, ledger, party ('||coalesce(nullif(party,''),'none')||'), booking ('||coalesce(booking_key,'none')||') and currency ('||ccy||') as the earlier journal '||va||' of '||strftime(vdate,'%d-%m-%Y')||' - two separate vouchers, not the debit and credit of one entry (ledgers: '||legs||'). Narration of '||va||': '||coalesce(nullif(left(regexp_replace(na,'\s+',' ','g'),90),''),'(none)')||'. Narration of '||vb||': '||coalesce(nullif(left(regexp_replace(nb,'\s+',' ','g'),90),''),'(none)')||'.' detail
  from zs where rn2 = 1),
-- The same supplier cost twice on one booking: two purchase vouchers of one supplier, booking, currency and amount, with no debit
-- note taking either back - the booking still carries (about) twice the cost. A purchase, a debit note and a new purchase of the
-- same amount is a rebooking and is not listed.
pv as (select l.guid, any_value(l.vdate) vdate, any_value(l.vtype) vtype, any_value(l.vno) vno, any_value(l.vref) vref, l.party, l.booking_key, l.fx_ccy,
    round(sum(l.amount),2) amt, any_value(l.narration) n, any_value(guest_key(l.narration)) guest, any_value(checkin_of(l.narration)) ci, any_value(l.inv_ref) inv
  from v_lines l where l.vclass='PURCHASE' and l.cls='CREDITOR' and l.booking_key is not null group by l.guid, l.party, l.booking_key, l.fx_ccy),
pp as (select a.*, b.vno vno2, b.vdate vd2, b.vref vref2, b.n n2, b.guest guest2, b.ci ci2, b.inv inv2 from pv a join pv b
    on a.party=b.party and a.booking_key=b.booking_key and a.fx_ccy=b.fx_ccy and a.amt=b.amt and a.guid<b.guid
  join v_booking_pl p on p.booking_key=a.booking_key cross join thr t
  where a.amt >= t.small_floor and -p.supplier_cost_live >= 1.5*a.amt and p.n_purchase_live - p.n_dn - p.n_claim >= 2),
pr as (select vdate, vtype, vno, party, 'Supplier cost', booking_key, amt,
  'RESULT: '||case when conf_of(vref, n) = conf_of(vref2, n2) or inv = inv2 or (guest = guest2 and ci = ci2)
       then 'STRONG: '||case when conf_of(vref, n) = conf_of(vref2, n2) then 'same supplier confirmation '||conf_of(vref, n)
                             when inv = inv2 then 'both quote customer invoice '||inv else 'same guest and check-in' end||
            ' - most likely the same stay bought twice. Check the supplier statement; if paid twice, claim the second payment back.'
       else 'MEDIUM: same supplier, booking, currency and amount, but the confirmation, guest or check-in differ - an extra room or a second stay, or a duplicate. Check the supplier portal.' end||
  ' | Supplier cost '||amt||' '||fx_ccy||' on booking '||booking_key||' in two purchase vouchers: '||vno||' on '||strftime(vdate,'%d-%m-%Y')||' and '||vno2||' on '||strftime(vd2,'%d-%m-%Y')||
  '; no debit note takes either back. Narration of '||vno||': '||left(regexp_replace(n,'\s+',' ','g'),90)||'. Narration of '||vno2||': '||left(regexp_replace(n2,'\s+',' ','g'),90)||'.'
  from pp)
select * from jr union all select * from pr;

-- @check FX1 | ALL | Voucher recorded at an exchange rate away from that day's usual rate
-- Adapted: the party ledger's currency is also read from names such as "Goelevate - USD" or "elevate_qtech - eur" (any capitals).
with r as (select l.guid, l.vdate, l.fx_ccy, l.amount/l.fx_amount rate, l.vtype, l.vno, l.party, l.ledger, l.cls, l.booking_key, l.amount, l.fx_amount, l.vclass,
    case when l.cls in ('CREDITOR','DEBTOR') then nullif(regexp_extract(upper(l.ledger),'[- ](USD|EUR|GBP|AED|SGD|THB|INR|CHF|PLN|SEK|JPY)\s*$',1),'') end led_ccy
  from v_lines l cross join meta m where l.fx_ccy<>m.currency and abs(l.fx_amount)>=10 and l.cls<>'FX'),
md as (select vdate, fx_ccy, median(rate) med, count(*) c from r group by all),
x as (select r.*, md.med, r.amount - r.fx_amount*md.med eff from r join md using(vdate, fx_ccy) cross join thr t
  where md.c >= 5 and abs(r.rate/md.med-1)*100 > t.rate_tol_pct),
v as (select guid, any_value(vdate) vdate, any_value(vtype) vtype, any_value(vno) vno, any_value(party) party, any_value(booking_key) bk, any_value(vclass) vc,
    string_agg(distinct ledger, ' | ' order by ledger) leds, any_value(fx_ccy) ccy, max(abs(fx_amount)) fxa, any_value(rate) rate, any_value(med) med,
    max(led_ccy) led_ccy, any_value(rate) filter (where led_ccy is not null) rate_party,
    sum(case when cls in ('REVENUE','OTHER_DIRECT_INCOME','SUPPLIER_COST','DIRECT_COST','OVERHEAD','OTHER_INCOME') then eff end) eff_pl,
    coalesce(nullif(round(sum(case when cls in ('DEBTOR','CREDITOR','OTHER_BS') then eff end),2),0), max(abs(case when cls in ('DEBTOR','CREDITOR','OTHER_BS','BANK_CASH') then eff end))) eff_party
  from x group by guid),
tg as (select r.fx_ccy, median(r.rate) med, count(*) c from r group by all having count(*) >= 5),
vt as (select v.*, tg.med tg_med from v cross join thr t left join tg on tg.fx_ccy=v.led_ccy
       where v.led_ccy<>v.ccy and abs(v.rate_party/tg.med-1)*100 <= t.rate_tol_pct),
-- Meeting 04-Dec-2026: an entry whose rate is within 1.5% of the usual rate of the ledger's own currency, USD, EUR or GBP - that day's
-- rate where the day has one, else the period's - (or is 1, the company's own currency) is most likely a wrong currency tag, not a
-- wrong rate. Tested first, for every kind of voucher.
alt0 as (select v.guid, md.fx_ccy c, md.med m from v join md on md.vdate = v.vdate and md.c >= 5 and md.fx_ccy <> v.ccy
           and (md.fx_ccy in ('USD','EUR','GBP') or md.fx_ccy = v.led_ccy)
         union all
         select v.guid, tg.fx_ccy, tg.med from v join tg on tg.fx_ccy <> v.ccy and (tg.fx_ccy in ('USD','EUR','GBP') or tg.fx_ccy = v.led_ccy)),
alt as (select a.guid, arg_min(a.c, abs(v.rate/a.m-1)) c2, arg_min(a.m, abs(v.rate/a.m-1)) m2, min(abs(v.rate/a.m-1)) dev
  from alt0 a join v using(guid) group by 1),
-- Meeting 04-Dec-2026 (sample: booked 11-Apr-2025, cancelled 20-May-2026): for a credit note, debit note or claim, find the original
-- sale or purchase of the same booking in the file (by GRN / BID quoted in the narration, the same side, the same currency, dated on
-- or before the reversal) and show both rates and what each forex policy would give. The policy is GRN's to confirm; neither is assumed.
fs as (select min(vdate) file_start from lines_all),
origl as (select k.booking_key, t.side, a.fx_ccy, a.vdate, a.amount/a.fx_amount rate
  from booking_tok k join ref_tok t using(tok) join lines_all a on a.guid=t.guid join ledgers m on m.ledger=a.ledger
  where k.booking_key in (select bk from v where vc in ('CREDIT_NOTE','DEBIT_NOTE','SUPPLIER_CLAIM'))
    and t.vtype in ('Online Booking','Sales','Online Purchase','Purchase') and lower(m.primary_group) in ('sundry debtors','sundry creditors')
    and abs(a.fx_amount) >= 10 and a.fx_ccy <> (select currency from meta)),
o as (select v.guid, arg_min(ol.rate, ol.vdate) rate0, min(ol.vdate) d0, any_value(ol.side) side
  from v join origl ol on ol.booking_key = v.bk and ol.fx_ccy = v.ccy and ol.vdate <= v.vdate
   and ol.side = case when v.vc = 'CREDIT_NOTE' then 'customer' else 'supplier' end
  group by v.guid),
-- a same-day "original" of a booking made before the file starts is a re-issue, not the original: treated as not in the file
w as (select v.*, x2.tg_med, al.c2, al.m2, al.dev, o.side, fs.file_start, grn_month(v.bk) gm,
    case when o.d0 = v.vdate and grn_month(v.bk) < fs.file_start then null else o.rate0 end rate0,
    case when o.d0 = v.vdate and grn_month(v.bk) < fs.file_start then null else o.d0 end d0,
    v.vc in ('CREDIT_NOTE','DEBIT_NOTE','SUPPLIER_CLAIM') is_rev, (select currency from meta) base,
    case when x2.tg_med is not null then 1 when abs(v.rate-1) < 0.0005 then 2 when al.dev <= 0.015 then 3 else 0 end tag
  from v left join (select guid, tg_med from vt) x2 using(guid) left join alt al using(guid) left join o using(guid) cross join fs)
select vdate, vtype, vno, party, leds, bk, case when tag = 1 then 0 else round(coalesce(eff_pl, eff_party),2) end,
  ccy||' '||round(fxa,2)||' at '||round(rate,4)||' against the day''s usual rate of '||round(med,4)||' ('||round(100*(rate/med-1),1)||'%). '||
  case when tag = 1 then 'RESULT: Currency tag only: the ledger is in '||led_ccy||' and the rate fits the usual '||led_ccy||' rate of the period ('||round(tg_med,4)||'). The amount in the books looks right; the entry is tagged '||ccy||' instead of '||led_ccy||'. Correct the currency on the entry. No amount is shown.'
       when tag = 2 then 'RESULT: Wrong currency tag: the rate is 1, so the amount was entered in '||base||' but tagged '||ccy||'. Either the tag is wrong (correct it; no effect) or the '||base||' amount was never converted (the amount shown is the effect). Check the invoice.'
       when tag = 3 then 'RESULT: Wrong currency tag likely: the rate is within 1.5% of the usual '||c2||' rate ('||round(m2,4)||'), not '||ccy||'. Either the tag is wrong (correct it; no effect) or the rate is wrong (the amount shown is the effect if the usual '||ccy||' rate is right). Check the invoice or bank advice.'
       when is_rev and rate0 is not null then
         'RESULT: Reversal '||case when abs(rate/rate0-1) < 0.002 then 'at the original rate' else 'at neither the original rate nor the day''s rate' end||
         '. Original '||case when side='customer' then 'sale' else 'purchase' end||' '||strftime(d0,'%d-%m-%Y')||' at '||round(rate0,4)||'; this '||vtype||' '||strftime(vdate,'%d-%m-%Y')||
         ' at '||round(rate,4)||' ('||datediff('day', d0, vdate)||case when datediff('day', d0, vdate) = 1 then ' day' else ' days' end||' later); usual rate that day '||round(med,4)||'. In '||base||': at the original rate the reversal is '||round(fxa*rate0,2)||
         ' (no exchange difference on the booking); at the day''s rate '||round(fxa*med,2)||' (exchange '||
         case when (case when side='customer' then -1 else 1 end)*(med-rate0) >= 0 then 'gain ' else 'loss ' end||round(abs(fxa*(med-rate0)),2)||
         case when side='customer' then case when med<rate0 then ': less' else ': more' end||' paid back to the customer' else case when med>rate0 then ': more' else ': less' end||' received back from the supplier' end||' than first booked); as booked '||round(fxa*rate,2)||'. '||
         case when gm < file_start then 'The booking dates from '||strftime(gm,'%b-%Y')||', before the file starts: the first '||case when side='customer' then 'sale' else 'purchase' end||' in the file may itself be a re-issue - get the first rate from the earlier books. ' else '' end||
         case when abs(rate/rate0-1) < 0.002 then 'Reversing at the original rate is a common policy - confirm GRN''s forex policy before treating it as an error.'
              else 'This rate matches no policy: ask how it was chosen, and confirm GRN''s forex policy (original rate or day''s rate).' end
       when is_rev then
         'RESULT: Reversal - original not in this file. No '||case when vc='CREDIT_NOTE' then 'sale' else 'purchase' end||' of this booking in the same currency is dated on or before it'||
         case when gm < file_start then ' (the booking dates from '||strftime(gm,'%b-%Y')||', before the file starts '||strftime(file_start,'%d-%m-%Y')||')' else '' end||
         ': get the original rate from the earlier books or the invoice before judging this one. '||
         case when eff_pl is not null then 'Effect on income or cost if the day''s rate is right: '||round(eff_pl,2)||'.' else 'The gap of '||round(coalesce(eff_party,0),2)||' sits in the party balance.' end||
         ' Confirm GRN''s forex policy (original rate or day''s rate).'
       when eff_pl is not null then 'RESULT: Rate away from the day''s rate. Effect on income or cost if the usual rate is right: '||round(eff_pl,2)||' (minus = profit shown too low). Check the rate against the invoice or bank advice and that the currency of the entry is right.'
       else 'RESULT: Rate away from the day''s rate, no income or cost line: the gap of '||round(coalesce(eff_party,0),2)||' sits in the party balance and will come out later as exchange gain or loss. Check the rate against the invoice or bank advice and that the currency of the entry is right.' end
from w
where abs(coalesce(eff_pl, eff_party, 0)) >= (select small_floor from thr);

-- @check FX2 | ALL | Forex gain/loss adjustment vouchers on the last day of the month
select vdate, vtype, vno, party, ledger, booking_key, amount, coalesce(nullif(narration,''),'(no narration)')||' | other side: '||
  coalesce((select string_agg(distinct l2.ledger, '; ' order by l2.ledger) from v_lines l2 where l2.guid=l.guid and l2.ledger not ilike 'Reali%ed Exchange%'),'')
from v_lines l where ledger ilike 'Reali%ed Exchange%' and vdate = last_day(vdate) and (vtype ilike 'Forex Gain%' or narration ilike 'Forex Gain/Loss Adjustment%');

-- @check RO1 | ALL | Round-off carrying real money
with v as (select l.guid, any_value(l.vdate) vdate, any_value(l.vtype) vtype, any_value(l.vno) vno, any_value(l.party) party, any_value(l.booking_key) bk,
    any_value(l.vclass) vclass, sum(l.amount) amt, any_value(l.fx_ccy) ccy, sum(l.fx_amount) fxa
  from v_lines l where l.ledger ilike 'round off' and l.guid not in (select guid from staff_voucher)
    and not staff_text(l.party||' | '||l.ledger||' | '||l.narration)
  group by l.guid),
w as (select v.*, t.roundoff_max, t.roundoff_list_min from v cross join thr t
  where abs(amt) > t.roundoff_max and not (vclass in ('SALE','CREDIT_NOTE') and abs(fxa) < 1))
select vdate, vtype, vno, party, 'Round Off', bk, amt, 'Round-off in voucher '||round(amt,2)||coalesce(' ('||ccy||' '||round(fxa,2)||')','')
from w where abs(amt) >= roundoff_list_min
union all
select max(vdate), vtype, '('||count(*)||' vouchers)', null, 'Round Off', null, round(sum(amt),2),
  count(*)||' '||vtype||' vouchers each carry a round-off between '||any_value(roundoff_max)||' and '||any_value(roundoff_list_min)||'; together '||round(sum(amt),2)||' (adding without sign '||round(sum(abs(amt)),2)||')'
from w where abs(amt) < roundoff_list_min group by vtype;

-- @check RO2 | ALL | Customer invoices rounded to a whole unit of the billing currency
with r as (select l.guid, arg_max(l.fx_ccy, abs(l.amount)) ccy, sum(l.amount) amt, sum(l.fx_amount) fxa, any_value(l.vdate) d
  from v_lines l where l.ledger ilike 'round off' and l.vclass in ('SALE','CREDIT_NOTE') group by l.guid
  having abs(sum(l.fx_amount)) < 1 and abs(sum(l.amount)) >= 0.005)
select max(d), 'Summary', '('||count(*)||' vouchers)', null, 'Round Off', null, round(sum(amt),2),
  count(*)||' customer invoices/credit notes billed in '||ccy||' were rounded to a whole '||ccy||' ('||count(*) filter (where amt>0)||' up, '||count(*) filter (where amt<0)||' down); the difference ('||ccy||' '||round(sum(fxa),2)||') went to Round Off instead of sales'
from r group by ccy;

-- @check TX1 | AMAN | Output GST not at the expected rate
with v as (select guid, any_value(vdate) vdate, any_value(vtype) vtype, any_value(vno) vno, any_value(party) party, any_value(booking_key) bk,
  sum(case when ledger='ServiceFee' then amount else 0 end) fee, sum(case when cls in ('REVENUE','OTHER_INCOME','OTHER_DIRECT_INCOME') and ledger not ilike 'round off' then amount else 0 end) rev,
  sum(case when ledger='IGST' then amount else 0 end) igst,
  sum(case when ledger='CGST' then amount else 0 end) cgst, sum(case when ledger='SGST' then amount else 0 end) sgst
  from v_lines where vclass in ('SALE','CREDIT_NOTE') group by guid),
x as (select *, igst+cgst+sgst gst, case when fee<>0 then fee else rev end base from v)
select vdate, vtype, vno, party, 'GST', bk, gst,
  case when igst<>0 and cgst<>0 then 'IGST and CGST both charged'
       when abs(cgst-sgst)>0.02 then 'CGST '||cgst||' <> SGST '||sgst
       else 'GST '||round(gst,2)||' on base '||round(base,2)||' = '||round(100*gst/nullif(base,0),2)||'%' end
from x where (igst<>0 and cgst<>0) or abs(cgst-sgst)>0.02
  or (fee<>0 and abs(gst-0.18*fee) > 1)
  or (fee=0 and gst<>0 and abs(gst-0.18*base) > 1 and abs(gst-0.05*base) > 1);

-- @check TX4 | AMAN | GST charged on an interest invoice
select any_value(vdate), any_value(vtype), any_value(vno), any_value(party), 'GST on interest', null,
  sum(case when cls='TAX' then amount else 0 end), 'GST '||round(sum(case when cls='TAX' then amount else 0 end),2)||' on interest '||round(sum(case when ledger ilike '%interest%' then amount else 0 end),2)||
  ', booked to "'||any_value(case when ledger ilike '%interest%' then ledger end)||'". Narration: '||left(regexp_replace(any_value(narration),'\s+',' ','g'),120)
from v_lines where vclass in ('SALE','CREDIT_NOTE') group by guid
having sum(case when ledger ilike '%interest%' then abs(amount) else 0 end)>0 and sum(case when cls='TAX' then abs(amount) else 0 end)>0;

-- @check TX2 | AMAN | TDS deducted at a rate not allowed for the section in the ledger name
with v as (select guid, any_value(vdate) vdate, any_value(vno) vno, any_value(narration) narr,
  max(case when cls='TAX' and ledger ilike 'TDS%' then ledger end) tds_ledger, sum(case when cls='TAX' and ledger ilike 'TDS%' then amount else 0 end) tds,
  max(case when cls='CREDITOR' then party end) payee,
  -sum(case when cls in ('OVERHEAD','DIRECT_COST','SUPPLIER_COST','OTHER_BS') and amount<0 and ledger not ilike 'TDS%' then amount else 0 end) gross,
  -min(case when cls in ('OVERHEAD','DIRECT_COST','SUPPLIER_COST') and amount<0 then amount end) top_line
  from v_lines where vclass='JOURNAL' group by guid),
x as (select *, round(100*tds/nullif(gross,0),2) rate, round(100*tds/nullif(top_line,0),2) rate_top, regexp_extract(tds_ledger,'(9[0-9][A-Z]?)',1) sec from v where tds_ledger is not null and tds>0)
select vdate, 'Journal', vno, payee, tds_ledger, null, tds, 'Rate '||rate||'% on '||round(gross,2)||' (section '||sec||')'
from x where sec in ('94J','94H','94C','94I') and top_line > 0 and not exists (select 1 from (values ('94J',2),('94J',10),('94H',2),('94C',1),('94C',2),('94I',2),('94I',10)) a(s,r)
  where a.s=x.sec and (abs(x.rate-a.r) <= 0.25 or abs(x.rate_top-a.r) <= 0.25));

-- @check TX3 | DMCC | Output VAT not 5% of the taxable line in the same voucher
with v as (select guid, any_value(vdate) vdate, any_value(vtype) vtype, any_value(vno) vno, any_value(party) party, any_value(booking_key) bk,
  sum(case when lower(ledger)='vat-5%' then amount else 0 end) vat, sum(case when cls in ('REVENUE','OTHER_DIRECT_INCOME') and ledger not ilike 'round off' then amount else 0 end) base
  from v_lines where vclass in ('SALE','CREDIT_NOTE') group by guid having sum(case when lower(ledger)='vat-5%' then 1 else 0 end)>0)
select vdate, vtype, vno, party, 'VAT-5%', bk, vat, 'VAT '||round(vat,2)||' vs 5% of '||round(base,2)||' = '||round(0.05*base,2)
from v where abs(vat-0.05*base) > 1;

-- @check OT1 | ALL | Test parties, suspense, write-off and short & excess entries
-- A test party is a party named "test", "tester" or "testing" as a word (not TESTINGXPERTS).
with o as (select l.guid, l.vdate, l.vtype, l.vno, l.party, l.ledger, l.booking_key, l.amount, 'Narration: '||coalesce(nullif(l.narration,''),'(none)') narr,
    (abs(l.amount) >= t.roundoff_list_min or l.ledger ilike '%suspense%' or l.ledger ilike 'write off%') big, t.roundoff_list_min lim,
    case when regexp_matches(l.party,'(?i)\btest(er|ing)?\b') then l.party else l.ledger end bal_of
  from v_lines l cross join thr t
  where (regexp_matches(l.party,'(?i)\btest(er|ing)?\b') or l.ledger ilike '%suspense%' or l.ledger ilike 'write off%' or l.ledger ilike 'short & excess%') and abs(l.amount)>=1
    -- a test party's voucher is listed once, on the test party's own line (not once per line of the voucher)
    and (not regexp_matches(l.party,'(?i)\btest(er|ing)?\b') or l.ledger = l.party or l.ledger ilike '%suspense%' or l.ledger ilike 'write off%'
         or l.ledger ilike 'short & excess%' or not exists (select 1 from v_lines z where z.guid = l.guid and z.ledger = l.party))
    and l.guid not in (select guid from staff_voucher)
    and not staff_text(l.party||' | '||l.ledger||' | '||l.narration)),
-- Meeting 04-Dec-2026: for each listed entry show the original balance, the amount, the approval, the purpose, the supporting and
-- (where available) who made it; highlight write-offs with no approval and test postings. The party's balance before and after the
-- entry is its trial-balance opening plus the day book up to the entry. Who entered or altered a voucher is not in the Tally export.
-- the party ledger whose balance is shown: for a test party its own line; otherwise the party ledger (debtor, creditor or other
-- balance-sheet ledger) that the entry hits on the other side of the voucher, the largest such line
o2 as (select o.*, case when o.ledger = o.party then o.ledger else coalesce((select arg_max(x.ledger, abs(x.amount)) from v_lines x
    where x.guid = o.guid and x.ledger <> o.ledger and x.cls in ('DEBTOR','CREDITOR','OTHER_BS')), o.party) end pl
  from o where o.big),
ot as (select o.*,
    (select coalesce(t.opening_cr - t.opening_dr, 0) from tb t where t.ledger = o.pl) +
      coalesce((select sum(x.amount) from v_lines x where x.ledger = o.pl and x.vdate < o.vdate), 0) bal0,
    coalesce((select sum(x.amount) from v_lines x where x.ledger = o.pl and x.guid = o.guid), 0) mv,
    (select max(x.vdate) from lines_all x where x.ledger = o.pl and x.vtype <> 'Journal' and x.vdate <= o.vdate and x.guid <> o.guid) last_deal,
    exists (select 1 from tb t where t.ledger = o.pl) is_led,
    case when regexp_matches(o.party,'(?i)\btest(er|ing)?\b') then 'TEST POSTING' when o.ledger ilike 'write off%' then 'Write-off'
         when o.ledger ilike '%suspense%' then 'Suspense' else 'Short & excess' end kind,
    approval_of(o.narr) appr,
    not regexp_matches(regexp_replace(o.narr, '^Narration: ', ''), '[A-Za-z]{3,}[^A-Za-z]+[A-Za-z]{3,}') no_purpose,
    list_distinct(regexp_extract_all(o.narr, '(?:CN|INV|DN|GRN|BID)[A-Za-z0-9/-]*[0-9]{2,}|[0-9]{6,}'))[1:3] refs
  from o2 o)
select ot.vdate, ot.vtype, ot.vno, ot.party, ot.ledger, ot.booking_key, ot.amount,
  'RESULT: '||case
     when kind = 'TEST POSTING' then 'TEST POSTING in the live books - a test party should carry nothing. Ask who posted it and why; reverse it.'
     when kind = 'Write-off' and appr is null then 'UNAUTHORISED? Write-off with NO APPROVAL QUOTED in the narration. Ask for the written approval and the reason.'
     when kind = 'Write-off' then 'Write-off, approval quoted ("'||left(appr,70)||'"). Obtain that approval in writing and check the approver may approve this amount.'
     when kind = 'Short & excess' and regexp_matches(ot.narr, '(?i)tol+er') then 'Short & excess booked under the stated tolerance ("'||left(trim(regexp_extract(regexp_replace(ot.narr, '^Narration: ', ''), '(?i)([^,;|]{0,30}tol+er[a-z]*[^,;|]{0,20})', 1)),60)||'"). Check the amount is within that tolerance of the invoice.'
     when appr is null then kind||' entry, NO APPROVAL QUOTED. Ask for the approval, the purpose and the supporting.'
     else kind||' entry, approval quoted ("'||left(appr,70)||'"). Obtain it in writing.' end||
  case when no_purpose then ' PURPOSE NOT STATED in the narration.' else '' end||
  ' | '||regexp_replace(ot.narr, '\s+', ' ', 'g')||'.'||
  case when len(refs) > 0 then ' References quoted: '||array_to_string(refs, ', ')||'.' else ' No reference or supporting quoted.' end||
  case when ot.is_led then ' Balance of '||ot.pl||' before this entry '||round(ot.bal0,2)||', after '||round(ot.bal0 + ot.mv,2)||' (plus = credit)'||
          case when abs(ot.bal0 + ot.mv) < 0.5 and abs(ot.bal0) >= 0.5 then ' - the entry clears the party.'
               when abs(ot.bal0 + ot.mv) < abs(ot.bal0) - 0.005 then '; the listed line is '||round(100*abs(ot.amount)/abs(ot.bal0),1)||'% of that balance'||
                 case when abs(abs(ot.mv) - abs(ot.amount)) > 0.01 then ' (the whole voucher moves it by '||round(ot.mv,2)||')' else '' end||'.'
               when kind = 'TEST POSTING' then '.'
               when abs(ot.mv) >= 0.005 then '; the entry does not reduce the overall balance - it settles one item inside a running account (for example a refund due): check that item on the party''s statement.'
               else '.' end||
          case when ot.last_deal is not null then ' Last other dealing with the party '||strftime(ot.last_deal,'%d-%m-%Y')||' ('||datediff('day', ot.last_deal, ot.vdate)||case when datediff('day', ot.last_deal, ot.vdate) = 1 then ' day' else ' days' end||' before).' else ' No other dealing with the party in the file.' end
       else '' end||
  coalesce(' Closing balance of '||ot.bal_of||': '||(round(tb.closing_cr-tb.closing_dr,2) + 0.0)||' (plus = credit).','')||
  ' Who entered or altered it: see Tally''s edit log (not in the export).'
from ot left join tb on tb.ledger = ot.bal_of
union all
select max(vdate), 'Small entries', '('||count(*)||' entries)', null, ledger, null, round(sum(amount),2),
  'RESULT: Small entries added together - '||count(*)||' entries under the listing limit. Debits '||round(-sum(case when amount<0 then amount else 0 end),2)||', credits '||round(sum(case when amount>0 then amount else 0 end),2)||'.'
from o where not big group by ledger having sum(abs(amount)) >= any_value(lim);

-- @check OT2 | ALL | Entries with group companies
with g as (select * from v_lines where (ledger ilike '%GRNCONNECT%' or ledger ilike '%GRN CONNECT%' or ledger ilike 'GRNINC%' or ledger ilike 'GRNDMCC%'
             or ledger ilike 'AMAN TRAVEL%' or parent ilike '%Branch%' or primary_group ilike 'Branch%') and abs(amount)>=1),
big as (select g.ledger, string_agg(strftime(g.vdate,'%d-%m-%Y')||' '||g.vtype||' '||g.vno||' '||round(g.amount,2)||coalesce(' ('||left(regexp_replace(nullif(g.narration,''),'\s+',' ','g'),70)||')',''), '; ' order by abs(g.amount) desc, g.vdate, g.vno, g.amount) txt
  from g cross join thr t where abs(g.amount) >= 20*t.journal_min group by 1)
select max(g.vdate), 'Ledger total', '('||count(distinct g.guid)||' vouchers)', null, g.ledger, null, round(sum(g.amount),2),
  count(*)||' lines in '||count(distinct g.guid)||' vouchers. Debits '||round(-sum(case when g.amount<0 then g.amount else 0 end),2)||', credits '||round(sum(case when g.amount>0 then g.amount else 0 end),2)||
  ', net '||round(sum(g.amount),2)||' (plus = we owe more or are owed less).'||coalesce(' Large single entries: '||left(any_value(big.txt),600),'')
from g left join big using(ledger) group by g.ledger;

-- @check OT3 | ALL | Dr/Cr label disagrees with the sign of the amount
select vdate, vtype, vno, party, ledger, booking_key, amount, drcr||' label with amount '||amount from v_lines
where (drcr='Dr' and amount>0.005) or (drcr='Cr' and amount<-0.005);

-- @check TX5 | AMAN | Package sale where GST is charged only on the service fee
with v as (select guid, any_value(vdate) vdate, any_value(vtype) vtype, any_value(vno) vno, any_value(party) party, any_value(booking_key) bk,
  sum(case when ledger ilike '%PACKAGE%' and cls='REVENUE' then amount else 0 end) pkg,
  sum(case when ledger='ServiceFee' then amount else 0 end) fee,
  sum(case when ledger in ('IGST','CGST','SGST') then amount else 0 end) gst
  from v_lines where vclass in ('SALE','CREDIT_NOTE') group by guid
  having sum(case when ledger ilike '%PACKAGE%' and cls='REVENUE' then 1 else 0 end)>0)
select vdate, vtype, vno, party, 'SALES PACKAGE', bk, round(pkg,2),
  'Package value '||round(pkg,2)||'; GST charged '||round(gst,2)||' (= 18% of service fee '||round(fee,2)||' only). GST on package value + fee would be '||round(0.05*(pkg+fee),2)||' at 5% or '||round(0.18*(pkg+fee),2)||' at 18%'
from v where abs(gst) < 0.04*abs(pkg);

-- @check TX6 | AMAN | Service bought from abroad with no reverse-charge GST
with v as (select guid, any_value(vdate) vdate, any_value(vtype) vtype, any_value(vno) vno, any_value(narration) nar,
  max(case when cls in ('CREDITOR','OTHER_BS','BANK_CASH') and amount>0 then ledger end) payee,
  string_agg(distinct case when cls in ('OVERHEAD','DIRECT_COST') then ledger end, ' | ' order by case when cls in ('OVERHEAD','DIRECT_COST') then ledger end) exp,
  -sum(case when cls in ('OVERHEAD','DIRECT_COST') then amount else 0 end) base,
  sum(case when ledger ilike 'REVERSE CHARGED%' then 1 else 0 end) n_rcm,
  sum(case when ledger in ('Input IGST','Input CGST','Input SGST') then 1 else 0 end) n_itc
  from v_lines group by guid)
select vdate, vtype, vno, payee, exp, null, round(base,2),
  'No reverse-charge IGST on this foreign service. IGST at 18% would be '||round(0.18*base,2)||'. Bill: '||left(replace(nar,chr(9),' '),90)
from v where base > 1000 and n_rcm=0 and n_itc=0
  and exp not similar to '.*(SHORT|BANK CHARGES|Booking.com|Discount|Write Off|OUTWARD REMITTANCE|HOTEL BEDS|compensation).*'
  and coalesce(payee,'') not ilike '%expedia%'
  and not regexp_matches(nar, '(?i)\btravel\b|\bvisa\b')
  and regexp_matches(coalesce(payee,'')||' '||nar, '(?i)\b(EURO?|USD|GBP|SGD)\b|foreign spend|\bLLC\b|\bOU\b|GMBH|DUBLIN|PARIS|GERMANY|SAN FRANCISCO');

-- @check TX7 | AMAN | GST input credit taken on promotional give-aways
with v as (select guid, any_value(vdate) vdate, any_value(vtype) vtype, any_value(vno) vno, any_value(narration) nar,
  max(case when cls in ('CREDITOR','OTHER_BS','BANK_CASH') and amount>0 then ledger end) payee,
  string_agg(distinct case when cls in ('OVERHEAD','DIRECT_COST') then ledger end, ' | ' order by case when cls in ('OVERHEAD','DIRECT_COST') then ledger end) exp,
  -sum(case when ledger in ('Input IGST','Input CGST','Input SGST') then amount else 0 end) itc
  from v_lines group by guid)
select vdate, vtype, vno, payee, exp, null, round(itc,2), 'Input credit '||round(itc,2)||' on: '||left(replace(nar,chr(9),' '),100)
from v where itc>0 and exp ilike '%PROMOTION%'
  and regexp_matches(nar, '(?i)note ?book|carry bag|ball pen|t-? ?shirt|gift|hamper|mug|diary|lanyard|cap\b')
  and not regexp_matches(nar, '(?i)brochure|printing of');

-- @check TX8 | AMAN | CGST + SGST input credit from a supplier outside Delhi
with v as (select guid, any_value(vdate) vdate, any_value(vtype) vtype, any_value(vno) vno, any_value(narration) nar,
  max(case when cls in ('CREDITOR','OTHER_BS','BANK_CASH','DEBTOR') and amount>0 then ledger end) payee,
  string_agg(distinct case when cls in ('OVERHEAD','DIRECT_COST') then ledger end, ' | ' order by case when cls in ('OVERHEAD','DIRECT_COST') then ledger end) exp,
  -sum(case when ledger in ('Input CGST','Input SGST') then amount else 0 end) cs
  from v_lines group by guid)
select vdate, vtype, vno, payee, exp, null, round(cs,2), 'CGST+SGST credit '||round(cs,2)||' from '||payee||'. Confirm the place of supply was Delhi; if not, IGST should have been charged'
from v where cs>0 and regexp_matches(coalesce(payee,''), '(?i)MUMBAI|PUNE|BENGALURU|BANGALORE|HYDERABAD|CHENNAI|KOLKATA|KOLKATTA|SHIMLA|SHIMAL|VAPI|THANE|JAIPUR|AHMEDABAD|MYSORE|GOA|CHANDIGARH|LUCKNOW|INDORE|KOCHI|SURAT')
  and not regexp_matches(coalesce(payee,''), '(?i)DELHI')
  and not regexp_matches(nar, '(?i)GSTI?N\s*(NO\.?)?\s*:?\s*07[A-Z]{5}[0-9]{4}');

-- @check TX9 | AMAN | Input credit on unusual entries
with v as (select guid, any_value(vdate) vdate, any_value(vtype) vtype, any_value(vno) vno, any_value(narration) nar,
  max(case when cls in ('CREDITOR','OTHER_BS','BANK_CASH','DEBTOR') and amount>0 then ledger end) payee,
  string_agg(distinct case when cls in ('OVERHEAD','DIRECT_COST') then ledger end, ' | ' order by case when cls in ('OVERHEAD','DIRECT_COST') then ledger end) exp,
  -sum(case when cls in ('OVERHEAD','DIRECT_COST') then amount else 0 end) base,
  sum(case when cls in ('OVERHEAD','DIRECT_COST') and amount<0 then -amount else 0 end) gross_dr,
  -sum(case when ledger in ('Input IGST','Input CGST','Input SGST') then amount else 0 end) itc,
  max(case when cls in ('CREDITOR','OTHER_BS','DEBTOR') and amount>0 then 1 else 0 end) has_party
  from v_lines group by guid)
select vdate, vtype, vno, payee, exp, null, round(itc,2),
  case when abs(base)<1 then 'Cost of '||round(gross_dr,2)||' is debited and credited in the same entry (net nil), yet input credit '||round(itc,2)||' is taken. Confirm where the cost itself is recorded'
       else 'Card statement shows a different supplier from the ledger "'||payee||'": '||left(replace(nar,chr(9),' '),120)||'. Confirm the GST invoice is from the ledger supplier and is in GSTR-2B' end
from v where itc>0 and (abs(base)<1 and gross_dr>0
  or (regexp_matches(nar, '(?i)induslnd|indusind|amex|card') and payee is not null and has_party=1
      and strpos(lower(nar), lower(split_part(trim(payee),' ',1)))=0));

-- @check TY1 | AMAN | TDS rate does not match the nature of the service
with v as (select guid, any_value(vdate) vdate, any_value(vtype) vtype, any_value(vno) vno,
  max(case when cls in ('CREDITOR','OTHER_BS') and amount>0 then ledger end) payee,
  string_agg(distinct case when cls in ('OVERHEAD','DIRECT_COST') then ledger end, ' | ' order by case when cls in ('OVERHEAD','DIRECT_COST') then ledger end) exp,
  -sum(case when cls in ('OVERHEAD','DIRECT_COST') then amount else 0 end) base,
  sum(case when cls='TAX' and ledger ilike '%94J%' then amount else 0 end) tds
  from v_lines group by guid having sum(case when cls='TAX' and ledger ilike '%94J%' then 1 else 0 end)>0)
select vdate, vtype, vno, payee, exp, null, round(base,2),
  'TDS '||round(tds,2)||' = '||round(100*tds/base,2)||'% of '||round(base,2)||'. '||
  case when abs(tds/base-0.02)<0.003 then 'Booked as professional fees but deducted at 2% (technical-fee rate). At 10% the deduction would be '||round(0.10*base,2)
       else 'Booked as technical fees but deducted at 10%. At 2% the deduction would be '||round(0.02*base,2) end
from v where base>0 and ((abs(tds/base-0.02)<0.003 and exp similar to '.*(PROFESSIONAL|LEGAL|Professional).*')
  or (abs(tds/base-0.10)<0.003 and exp similar to '.*(Technical|TECHNICAL).*'));

-- @check TY2 | AMAN | Contract payment to a company with TDS at 1%
with v as (select guid, any_value(vdate) vdate, any_value(vtype) vtype, any_value(vno) vno, any_value(narration) nar,
  max(case when cls in ('CREDITOR','OTHER_BS') and amount>0 then ledger end) payee,
  -sum(case when cls in ('OVERHEAD','DIRECT_COST') then amount else 0 end) base,
  sum(case when cls='TAX' and ledger ilike '%94C%' then amount else 0 end) tds
  from v_lines group by guid having sum(case when cls='TAX' and ledger ilike '%94C%' then 1 else 0 end)>0)
select vdate, vtype, vno, payee, null, null, round(base,2),
  'TDS '||round(tds,2)||' (1%) on '||round(base,2)||'. At 2% it would be '||round(0.02*base,2)||'. '||coalesce('PAN in the narration: '||nullif(regexp_extract(nar,'(?i)PAN\s*(NO\.?)?\s*:?\s*([A-Z]{5}[0-9]{4}[A-Z])',2),'')||' (fourth letter '||substr(regexp_extract(nar,'(?i)PAN\s*(NO\.?)?\s*:?\s*([A-Z]{5}[0-9]{4}[A-Z])',2),4,1)||' = not an individual or HUF). ','')||left(replace(nar,chr(9),' '),80)
from v where base>0 and abs(tds/base-0.01)<0.003 and (regexp_matches(coalesce(payee,'')||' '||nar, '(?i)pvt|ltd|llp|limited|association|federation|society|tafi|chamber')
  or regexp_matches(nar, '(?i)PAN\s*(NO\.?)?\s*:?\s*[A-Z]{3}[ABCFGJLT][A-Z][0-9]{4}[A-Z]'));

-- @check TY3 | AMAN | Gift cards or benefits given to business contacts with no TDS
with v as (select guid, any_value(vdate) vdate, any_value(vtype) vtype, any_value(vno) vno, any_value(narration) nar,
  max(case when cls in ('CREDITOR','OTHER_BS','BANK_CASH') and amount>0 then ledger end) payee,
  string_agg(distinct case when cls in ('OVERHEAD','DIRECT_COST') then ledger end, ' | ' order by case when cls in ('OVERHEAD','DIRECT_COST') then ledger end) exp,
  -sum(case when cls in ('OVERHEAD','DIRECT_COST') then amount else 0 end) base,
  sum(case when cls='TAX' and ledger ilike '%TDS%' then 1 else 0 end) n_tds
  from v_lines group by guid)
select vdate, vtype, vno, payee, exp, null, round(base,2), 'No TDS. '||left(replace(nar,chr(9),' '),100)
from v where base>=20000 and n_tds=0 and exp ilike '%PROMOTION%' and regexp_matches(nar, '(?i)gift card|gift voucher|voucher|gift');

-- @check TY4 | AMAN | Professional fee of 1 lakh or more to an individual
with v as (select guid, any_value(vdate) vdate, any_value(vtype) vtype, any_value(vno) vno,
  max(case when cls in ('CREDITOR','OTHER_BS') and amount>0 then ledger end) payee,
  string_agg(distinct case when cls in ('OVERHEAD','DIRECT_COST') then ledger end, ' | ' order by case when cls in ('OVERHEAD','DIRECT_COST') then ledger end) exp,
  -sum(case when cls in ('OVERHEAD','DIRECT_COST') then amount else 0 end) base,
  sum(case when cls='TAX' and ledger ilike '%94J%' then amount else 0 end) tds
  from v_lines group by guid having sum(case when cls='TAX' and ledger ilike '%94J%' then 1 else 0 end)>0)
select vdate, vtype, vno, payee, exp, null, round(base,2), 'Fee '||round(base,2)||', TDS '||round(tds,2)
from v where base>=100000 and not regexp_matches(coalesce(payee,''), '(?i)pvt|ltd|llp|limited|& ?co|associates|consulting|solutions|automations|technolog|learning');

-- @check TZ1 | AMAN | Monthly GST transfer journal does not equal the GST on the period's own entries
with t as (select guid from v_lines where vclass='JOURNAL' and (ledger ilike 'PAYABLE %GST' or ledger ilike 'E Cr L%') group by guid),
o as (select ledger, sum(case when vclass in ('SALE','CREDIT_NOTE') then amount else 0 end) month_tax,
             -sum(case when guid in (select guid from t) then amount else 0 end) moved
      from v_lines where ledger in ('IGST','CGST','SGST') group by ledger),
i as (select ledger, -sum(case when guid not in (select guid from t) then amount else 0 end) month_itc,
             sum(case when guid in (select guid from t) then amount else 0 end) moved
      from v_lines where ledger in ('Input IGST','Input CGST','Input SGST','INPUT RCM IGST','INPUT RCM CGST','INPUT RCM SGST') group by ledger),
j as (select any_value(vdate) vdate, any_value(vno) vno, guid from v_lines where guid in (select guid from t) group by guid)
select (select max(vdate) from j), 'Journal', (select string_agg(vno, ', ' order by vno) from j), null, ledger, null, round(moved-month_tax,2),
  'Output tax on '||(select period_label from per)||' invoices less credit notes '||round(month_tax,2)||'; moved to GST payable '||round(moved,2)
from o where abs(moved-month_tax)>10
union all
select (select max(vdate) from j), 'Journal', (select string_agg(vno, ', ' order by vno) from j), null, ledger, null, round(moved-month_itc,2),
  'Input credit booked on '||(select period_label from per)||' entries '||round(month_itc,2)||'; moved to the electronic credit ledger '||round(moved,2)
from i where abs(moved-month_itc)>10;

-- @check TZ2 | AMAN | Sales invoice with no GST at all
with v as (select guid, any_value(vdate) vdate, any_value(vtype) vtype, any_value(vno) vno, any_value(party) party, any_value(narration) nar, any_value(booking_key) bk,
  sum(case when cls in ('REVENUE','OTHER_DIRECT_INCOME','OTHER_INCOME') and ledger not ilike 'round off' then amount else 0 end) inc,
  sum(case when ledger in ('IGST','CGST','SGST') then 1 else 0 end) n_gst,
  max(case when cls='DEBTOR' then fx_ccy end) bill_ccy
  from v_lines where vclass='SALE' group by guid)
select vdate, vtype, vno, party, case when regexp_matches(party,'(?i)grn ?connect') then 'Group company charge' else 'Sales invoice' end, bk, round(inc,2),
  case when regexp_matches(party,'(?i)grn ?connect') then 'Charge to a group company with no GST, billed in '||coalesce(bill_ccy,'?')||
       case when bill_ccy='INR' then ' (rupees: confirm how the money is received)' else '' end||'. ' else 'No GST charged. ' end||
  left(replace(nar,chr(9),' '),110)
from v where n_gst=0 and inc>=1000;

-- @check UB1 | ALL | Supplier balances and parked credits taken to income by journal
with j as (select l.guid, any_value(l.vdate) vdate, any_value(l.vtype) vtype, any_value(l.vno) vno, any_value(l.narration) narr,
    sum(case when l.cls in ('OTHER_DIRECT_INCOME','OTHER_INCOME','REVENUE') then l.amount else 0 end) inc,
    string_agg(distinct case when l.cls in ('OTHER_DIRECT_INCOME','OTHER_INCOME','REVENUE') then l.ledger end, ' | ' order by case when l.cls in ('OTHER_DIRECT_INCOME','OTHER_INCOME','REVENUE') then l.ledger end) inc_led,
    string_agg(distinct case when l.cls in ('CREDITOR','DEBTOR','OTHER_BS') then l.ledger end, ' | ' order by case when l.cls in ('CREDITOR','DEBTOR','OTHER_BS') then l.ledger end) from_led,
    max(case when l.cls in ('OTHER_DIRECT_INCOME','OTHER_INCOME','REVENUE') and l.ledger ilike 'REBOOKING FROM SAME SUPPLIER%' and l.booking_key is null then 1 else 0 end) rb,
    max(case when l.cls in ('OTHER_DIRECT_INCOME','OTHER_INCOME','REVENUE') and regexp_matches(l.ledger,'(?i)^write.?back') then 1 else 0 end) wb
  from v_lines l where l.vclass='JOURNAL' group by l.guid),
pur as (select ledger, sum(amount) bought from v_lines where vclass='PURCHASE' and cls='CREDITOR' group by 1),
s as (select l.ledger party, string_agg(distinct o.ledger, ' | ' order by o.ledger) src
  from v_lines l join v_lines o on o.guid=l.guid and o.ledger<>l.ledger
  where l.vclass='JOURNAL' and l.cls='DEBTOR' and l.amount>0 and o.amount<0 and regexp_matches(o.ledger,'(?i)misc.{0,3}credit|disputed credit|unclaimed|unidentified')
  group by l.ledger),
inv as (select l.guid, any_value(l.vdate) vdate, any_value(l.vtype) vtype, any_value(l.vno) vno, any_value(l.party) party, any_value(l.narration) narr,
    sum(case when l.cls in ('REVENUE','OTHER_DIRECT_INCOME','OTHER_INCOME') then l.amount else 0 end) inc, sum(case when l.cls='TAX' then l.amount else 0 end) tax
  from v_lines l where l.vclass='SALE' and l.booking_key is null group by l.guid)
select j.vdate, j.vtype, j.vno, j.from_led, j.inc_led, null, round(j.inc,2),
  case when j.inc>0 then 'Balance of '||j.from_led||' moved to income ('||j.inc_led||').'||
         coalesce(' This is '||round(100*j.inc/nullif(p.bought,0),2)||'% of the purchases booked from this supplier in the period ('||round(p.bought,2)||').','')||
         case when day(j.vdate)<=4 then ' Dated in the first four days of the month, so the bookings behind it are from earlier months.' else '' end
       else 'REVERSAL: income in '||j.inc_led||' was reduced and the amount put back on '||j.from_led||'. A balance written back can still be claimed.' end||
  ' No booking reference. Narration: '||coalesce(nullif(left(regexp_replace(j.narr,'\s+',' ','g'),100),''),'(none)')
from j left join pur p on p.ledger=j.from_led
where abs(j.inc) >= 1 and j.from_led is not null and (j.rb=1 or j.wb=1 or regexp_matches(j.narr,'(?i)unclaim|un-?deman'))
union all
select i.vdate, i.vtype, i.vno, i.party, 'Sales invoice settled by journal', null, round(i.inc,2),
  'Invoice on '||i.party||' for '||round(i.inc,2)||' plus tax '||round(i.tax,2)||'. The party''s account was cleared in the period by journal from: '||s.src||'. There is no receipt on this party. Narration: '||coalesce(nullif(left(regexp_replace(i.narr,'\s+',' ','g'),80),''),'(none)')
from inv i join s on s.party=i.party where i.inc >= 1;

-- @check BS1 | ALL | Closing balance on the unexpected side (new: reads the trial balance file)
select p.period_end, case when t.primary_group='Sundry Debtors' then 'Balance: customer in credit' when t.primary_group='Sundry Creditors' then 'Balance: supplier in debit'
    else 'Balance: cash below nil' end, null, t.ledger, t.parent_group, null, round(t.closing_cr - t.closing_dr, 2),
  case when t.primary_group='Sundry Debtors' then 'Customer in credit by '||round(t.closing_cr - t.closing_dr,2)
       when t.primary_group='Sundry Creditors' then 'Supplier in debit by '||round(t.closing_dr - t.closing_cr,2)
       else 'Cash account below nil by '||round(t.closing_cr - t.closing_dr,2) end||
  ' (opening '||round(t.opening_cr - t.opening_dr,2)||', period debits '||round(t.debit,2)||', credits '||round(t.credit,2)||', '||t.lines||' lines).'||
  case when t.lines = 0 then ' No movement in the period: the balance is older than the period.' else '' end
from tb t cross join thr h cross join per p
where ((t.primary_group='Sundry Debtors' and t.closing_cr - t.closing_dr >= h.idle_balance_min)
    or (t.primary_group='Sundry Creditors' and t.closing_dr - t.closing_cr >= h.idle_balance_min)
    or (lower(t.primary_group)='cash-in-hand' and t.closing_cr - t.closing_dr > 0.005))
  and upper(t.ledger) not in (select ledger from staff_ledger)
  and not staff_text(t.ledger||' | '||coalesce(t.parent_group,''))
  -- ledgers named or grouped as advances / deposits / prepaid wallets are meant to sit on that side ("EET ADVANCE TO SUPPLIER", "IOL WALLET")
  and not regexp_matches(t.ledger||' | '||coalesce(t.parent_group,''), '(?i)advance|deposit|prepaid|pre-paid|wallet')
  and not holding_text(t.ledger)          -- suspense, test and holding accounts are on BS2
order by abs(t.closing_cr - t.closing_dr) desc, t.ledger;

-- @check BS2 | ALL | Balances on suspense, test-party and holding accounts (new: reads the trial balance file)
-- OT1 sees only the entries of the period; a balance parked earlier and never cleared is seen only here.
select p.period_end, case when regexp_matches(t.ledger, '(?i)\btest\b') then 'Balance: test party' when t.ledger ilike '%suspense%' then 'Balance: suspense'
    else 'Balance: holding account' end, null, t.ledger, t.parent_group, null, round(t.closing_cr - t.closing_dr, 2),
  'Closing balance '||round(abs(t.closing_cr - t.closing_dr),2)||case when t.closing_cr >= t.closing_dr then ' Cr' else ' Dr' end||
  ' (opening '||round(abs(t.opening_cr - t.opening_dr),2)||case when t.opening_cr >= t.opening_dr then ' Cr' else ' Dr' end||', '||t.lines||' lines in the period).'||
  case when t.lines = 0 then ' Nothing moved in the period: the balance was parked earlier and has not been cleared.' else '' end||
  case when regexp_matches(t.ledger, '(?i)\btest\b') then ' A test party should carry no balance in the live books.' else '' end
from tb t cross join per p
where coalesce(t.nature,'') not in ('P&L','Difference') and holding_text(t.ledger) and abs(t.closing_cr - t.closing_dr) >= 1
  and upper(t.ledger) not in (select ledger from staff_ledger)
  and not staff_text(t.ledger||' | '||coalesce(t.parent_group,''))
order by abs(t.closing_cr - t.closing_dr) desc, t.ledger;

-- @check DP1 | ALL | Same bank or card reference and amount on more than one voucher (new: meeting 04-Dec-2026)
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
    nullif(regexp_extract(n, '(?i)\bch(?:q|eque)\.?\s*(?:no\.?)?\s*:?\s*([0-9]{5,})', 1), '')) bref from v),
d as (select bref, tot, count(*) k, string_agg(vtype||' '||vno||' ('||strftime(vdate,'%d-%m-%Y')||')', '; ' order by vdate, vno) lst
  from t where bref is not null and tot > 0 and guid not in (select guid from staff_voucher) group by bref, tot having count(*) > 1),
x as (select t.*, d.k, d.lst, row_number() over (partition by t.bref, t.tot order by t.vdate, t.vno) rn from t join d using(bref, tot))
select vdate, vtype, vno, party, null, bk, case when rn > 1 then tot end,
  case when rn = 1 then 'First voucher' else 'Copy '||(rn-1) end||' of reference '||bref||' for '||tot||', which is on '||k||' different vouchers: '||left(lst,300)||
  '. Check the bank or card statement: was the money received or paid once or '||k||' times? If once, the later voucher is a duplicate.'
from x order by bref, rn;

-- @check SN1 | ALL | Customer or supplier ledgers whose names look like the same party (new: meeting 04-Dec-2026)
-- Names are compared after dropping capitals, spaces, punctuation and company endings (LLC, Ltd, FZE ...). A currency tag is kept:
-- "Agoda - EUR" and "Agoda - USD" are two currency ledgers of one supplier by design; "HIGH STATE TRAVELS" and "High State Travels LLC" are not.
-- Not a money item: it is a question for the ledger masters, so the closing balances are in the text only.
with l as (select m.ledger, m.parent, m.primary_group, '' ccy,
    regexp_replace(regexp_replace(lower(m.ledger),
      '\b(llc|l\.l\.c|ltd|limited|pvt|private|fze|fzco|fzc|fz|llp|inc|co|company|the)\b', ' ', 'g'),
      '[^a-z0-9]', '', 'g') k
  from ledgers m where lower(m.primary_group) in ('sundry creditors','sundry debtors')
    and upper(m.ledger) not in (select ledger from staff_ledger)),
g as (select k, count(*) n, count(distinct primary_group) ng,
    string_agg(ledger||' ['||primary_group||coalesce(', '||nullif(ccy,''),'')||']', '; ' order by ledger) nm
  from l where length(k) >= 5 group by k having count(*) > 1)
select null, 'Ledger master', null, l.ledger, l.parent, null, null,
  g.n||' party ledgers look like the same name: '||left(g.nm,400)||'.'||
  case when g.ng > 1 then ' One is a customer and another a supplier: that can be right (a party that both buys and sells), but confirm it.' else '' end||
  coalesce(' Closing balance of this ledger: '||round(t.closing_cr-t.closing_dr,2)||' (plus = credit).','')||
  ' Before merging, confirm they are the same legal entity, currency and reporting key; if they are, keep one ledger.'
from l join g using(k) left join tb t on t.ledger = l.ledger order by k, l.ledger;
