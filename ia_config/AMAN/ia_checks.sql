-- Aman Travels: the company's own internal audit checks.
--
-- How this file works. The common checks are in ia_config/ia_checks.sql and run for every company. A check written here with the
-- same ID replaces the common one for Aman only; a new ID is added for Aman only. DMCC and INC never read this file.
-- The statements under "@view" run once, after the common tables (v_lines, v_vouchers, v_booking_pl, lines_all) are built.
--
-- Source of the changes below: GRN's remarks on the September 2026 check logic (Kavita Chauhan, mail of 08-12-2026, file
-- "GRN_Check_Logic_for_Sep-2026 - Copy.xlsx", sheet "Aman Travels"). Each remark was tested against the Apr-Oct 2026 day book
-- before the check was changed. The remark behind each change is quoted above the check.

-- @view
-- A reference knock-off: a journal whose every line is on one ledger and which nets to nil. It moves no balance; it only
-- sets one Tally bill reference off against another on the same party.
create or replace temp table aman_knockoff as
select guid from v_lines where vclass='JOURNAL' group by guid having count(distinct ledger)=1 and abs(sum(amount)) < 0.01;

-- The count of large journals in the report text ("N manual journals of ... or more") leaves these out too.
create or replace temp table jv_not_reviewed as select guid from aman_knockoff;

-- An exchange-difference journal: one party ledger against the exchange gain or loss ledger and nothing else. GRN treats
-- these as system-made. A journal that also moves an amount from one party to another is not one of these.
create or replace temp table aman_fx_settlement as
select guid from v_lines where vclass='JOURNAL' group by guid
having bool_or(cls='FX') and bool_and(cls in ('FX','DEBTOR','CREDITOR')) and count(distinct ledger) filter (where cls <> 'FX') = 1
  -- an exchange difference can only arise on a party kept in a foreign currency: a rupee ledger written off to the exchange
  -- ledger is a write-off, and stays in the journal checks
  and bool_and(cls = 'FX' or (not regexp_matches(ledger, '(?i)-\s*INR\s*$')
                              and ledger in (select ledger from lines_all where fx_ccy <> (select currency from meta))));

-- @check BC2 | AMAN | Supplier booking live but no live customer invoice
-- GRN remark (F02): "DN is manually updated under DN/2627/IND/256 on 24.09 ... BID was not in the DN voucher, now updated."
-- Test: the debit note exists with no booking number in it. It reverses the August purchase of the booking; a new purchase of the
-- same amount was booked the same day (a rebooking). The check finds such a debit note through the purchase number it quotes.
with tr as (select k.booking_key,
    count(distinct t.guid) filter (where t.side='customer' and (t.vdate < p.period_start or t.vdate > p.period_end)) n_out,
    count(distinct t.guid) filter (where t.side in ('journal','receipt')) n_jv,
    string_agg(distinct t.vtype||' '||t.vno||' '||strftime(t.vdate,'%d-%m-%Y'), '; ')
      filter (where (t.side='customer' and (t.vdate < p.period_start or t.vdate > p.period_end)) or t.side in ('journal','receipt')) lst
  from booking_tok k join ref_tok t using(tok) cross join per p group by 1),
-- a debit note with no booking number is tied to the booking through the purchase number written in it ("DN/2627/IND/256
-- PUR/2627/IND/1596 ..."): the purchase it reverses must itself quote the booking. Matching on amount alone is not enough, because a
-- rebooking has an old purchase, its reversal and a new purchase, all for the same amount.
dn0 as (select guid, any_value(vno) vno, any_value(vdate) vdate, regexp_extract(any_value(narration), '(PUR/[0-9]+/[A-Z]+/[0-9]+)', 1) pur
  from lines_all where regexp_matches(vtype, '(?i)debit note|\bDN\b') and not regexp_matches(narration, '(?i)\b(GRN|BID)-[0-9]') group by guid),
pu as (select vno, min(vdate) vdate, any_value(narration) narration from lines_all where vtype in ('Online Purchase','Purchase') group by vno),
dn as (select b.booking_key, string_agg(distinct dn0.vno||' of '||strftime(dn0.vdate,'%d-%m-%Y'), '; ') lst,
    string_agg(distinct pu.vno||' of '||strftime(pu.vdate,'%d-%m-%Y'), '; ') pur_lst, bool_and(pu.vdate < p.period_start) pur_before
  from v_booking_pl b join pu on position(upper(b.booking_key) in upper(pu.narration)) > 0 join dn0 on dn0.pur = pu.vno cross join per p
  where dn0.pur <> '' group by 1)
select first_date, 'Booking', booking_key, customer, supplier, booking_key, supplier_cost_live,
  case when dn.lst is not null and dn.pur_before then 'RESULT: Rebooking, not an unbilled stay. Debit note '||left(dn.lst,80)||' (no booking number in it) reverses the earlier purchase '||left(dn.pur_lst,80)||'; the purchase in the period replaces it, and the customer invoice is dated before the period (see TRAIL). Write the booking number in the debit note so the two purchases and the reversal meet. '
       when dn.lst is not null then 'RESULT: Debit note '||left(dn.lst,80)||' reverses purchase '||left(dn.pur_lst,80)||' of this booking but carries no booking number, so the cost still shows as live. Write the booking number in the debit note. '
       else '' end||
  'Net supplier cost (excluding MST rebooking fee) '||round(supplier_cost_live,2)||', net sales '||round(revenue,2)||
  ' (supplier bookings '||n_purchase_live||', debit notes '||n_dn||', disputed-credit claims '||n_claim||', invoices '||n_sale||', credit notes '||n_cn||').'||
  case when coalesce(tr.n_out,0) > 0 then ' TRAIL: '||tr.n_out||' customer invoice or credit note for this booking dated outside the audit period - likely timing, not missing revenue.' else '' end||
  case when coalesce(tr.n_jv,0) > 0 then ' TRAIL: '||tr.n_jv||' journal or receipt entr'||case when tr.n_jv=1 then 'y' else 'ies' end||' quote this booking - the sale may be under another reference.' else '' end||
  coalesce(' See: '||left(tr.lst,200)||'.','')
from v_booking_pl left join tr using(booking_key) left join dn using(booking_key)
where n_purchase_live - n_dn > 0 and -supplier_cost_live > (select small_floor from thr) and revenue < 0.01*(-supplier_cost_live);

-- @check BP3 | AMAN | Trading income or cost with no booking reference
-- GRN remark (F08): "Each sales and purchase transaction must include a BID number, except for miscellaneous sales raised for
-- integrations or other miscellaneous services." The list is unchanged; each line now says where it stands against that rule.
-- A line on SALES MISC counts as the allowed exception only when its narration names a service; the ledger name alone is not enough.
select vdate, vtype, vno, party, ledger, null, amount,
  case when regexp_matches(ledger, '(?i)^sales\s+misc') and regexp_matches(narration, '(?i)integration|platform|commission|\borc\b|support|\bapi\b|\bfees?\b|subscription') then
         'Allowed by GRN''s rule (miscellaneous sale): the narration names the service.'
       when regexp_matches(ledger, '(?i)^sales\s+misc') then
         'RESULT: Miscellaneous sale with no service named in the narration. GRN''s rule allows it only for integrations or other miscellaneous services: say what was sold.'
       when vclass = 'JOURNAL' then
         'Journal on a trading ledger (commission, provision or rounding): no booking number is expected. Agree it to its working.'
       else 'RESULT: Breaks GRN''s own rule - a sale or purchase entry with no BID. Write the booking number in the voucher.' end||
  ' No GRN / BID / invoice reference in the narration.'
from v_lines
where booking_key is null and cls in ('REVENUE','OTHER_DIRECT_INCOME','SUPPLIER_COST','DIRECT_COST') and abs(amount) >= 1
  and not regexp_matches(ledger, '(?i)deposit discount|bank charges|gateway')
  and not regexp_matches(narration, '(?i)\bManual\b.*\bCC\b|GATEWAY EBZ|\bCC - ')
  and not (regexp_matches(party, '(?i)grn ?connect') and regexp_matches(narration, '(?i)platform usage|business support'));

-- @check JV1 | AMAN | Large journals picked for review
-- GRN remark (F11): the Golden Wings journal is "an adjustment entry to knock off the Tally references ... knock-off entries
-- don't require approval." Test: in September 264 journals sit on one ledger only and net to nil, and they took most of the
-- places on this list. They are left out here and counted in the knock-off check (JV5), so the picks are journals that move
-- an amount from one ledger to another.
with j as (select l.guid, any_value(l.vdate) vdate, any_value(l.vtype) vtype, any_value(l.vno) vno, any_value(l.party) party, any_value(l.booking_key) bk,
    any_value(l.narration) narr, sum(l.debit) total_dr,
    max(case when l.cls in ('REVENUE','OTHER_DIRECT_INCOME','SUPPLIER_COST','DIRECT_COST','OVERHEAD','OTHER_INCOME','FX') then 1 else 0 end) pl,
    string_agg(distinct l.ledger, ' | ' order by l.ledger) leds
  from v_lines l where l.vclass='JOURNAL' group by l.guid),
f as (select j.*, t.journal_pick,
    case when trim(j.narr)='' then 1 else 0 end f_narr,
    case when j.pl=1 and day(j.vdate) >= day(last_day(j.vdate))-2 then 1 else 0 end f_end,
    case when round(j.total_dr,2) = round(j.total_dr/(t.journal_min/10))*(t.journal_min/10) then 1 else 0 end f_round
  from j cross join thr t where j.total_dr >= t.journal_min and j.guid not in (select guid from staff_voucher)
    and j.guid not in (select guid from aman_knockoff)),
p as (select *, row_number() over (order by f_narr+f_end+f_round desc, total_dr desc) rn from f where f_narr+f_end+f_round > 0)
select vdate, vtype, vno, party, left(leds,200), bk, round(total_dr,2),
  'Warning signs: '||concat_ws('; ', case when f_narr=1 then 'no narration' end, case when f_end=1 then 'posted to income or expense in the last three days of the month' end, case when f_round=1 then 'round amount' end)||
  '. Narration: '||coalesce(nullif(left(regexp_replace(narr,'\s+',' ','g'),200),''),'(none)')
from p where rn <= journal_pick;

-- @check JV2 | AMAN | Journals with no narration
-- GRN remark (F12): narration can be made compulsory for journals, "excluding system-generated FX gain/loss entries".
-- Reference knock-offs (JV5) and exchange-difference journals (one party against the exchange ledger) are left out, so this list is the journals a person
-- wrote, between two ledgers, with no explanation.
select vdate, vtype, vno, party, null, booking_key, total_dr, 'No narration'
from v_vouchers where vclass='JOURNAL' and trim(narration)=''
  and guid not in (select guid from aman_knockoff) and guid not in (select guid from aman_fx_settlement);

-- @check JV3 | AMAN | Journals posted on the last three days of the month to P&L ledgers
-- GRN remark (F13): the example "is not a provision. The expense is posted on the basis of the credit card statement."
-- The list is unchanged; each line now names the other side of the journal, so a card-statement posting or a supplier bill is
-- told apart from a provision, which is the entry that needs a working.
with o as (select guid,
    string_agg(distinct ledger, ' | ' order by ledger) filter (where cls in ('CREDITOR','OTHER_BS','BANK_CASH','DEBTOR')) other_side
  from v_lines where vclass='JOURNAL' group by guid)
select l.vdate, l.vtype, l.vno, l.party, l.ledger, l.booking_key, l.amount,
  case when regexp_matches(l.ledger, '(?i)^write\s*off') then 'RESULT: Write-off of a balance. Needs approval (see the write-off check). '
       when regexp_matches(l.narration, '(?i)unclaim') then 'RESULT: Unclaimed balance taken to income. Needs the working and approval. '
       when regexp_matches(coalesce(o.other_side,''), '(?i)provision') then 'RESULT: Provision. Needs its working and approval. '
       when regexp_matches(coalesce(o.other_side,''), '(?i)\bcard\b') then 'Card statement posting, not a provision. '
       when regexp_matches(coalesce(o.other_side,''), '(?i)payable') then 'Month-end payroll or statutory dues entry. '
       when o.other_side is null then 'No party or balance-sheet ledger on the other side (a transfer between income or expense ledgers). '
       else 'Bill or adjustment booked against a party. ' end||
  'Other side: '||coalesce(left(o.other_side,120),'(none)')||'. Narration: '||coalesce(nullif(l.narration,''),'(none)')
from v_lines l left join o using(guid) cross join thr t where l.vclass='JOURNAL' and day(l.vdate) >= day(last_day(l.vdate))-2
  and l.cls in ('REVENUE','OTHER_DIRECT_INCOME','SUPPLIER_COST','DIRECT_COST','OVERHEAD','OTHER_INCOME','FX') and abs(l.amount) >= t.journal_min/10;

-- @check JV5 | AMAN | Reference knock-off journals on one party
-- New for Aman, from GRN's remark on F11. One line per party: how many knock-off journals, their value, and how many have no
-- narration. Nothing listed here changes any balance. The risk is in the ageing: a knock-off decides which bills show as paid.
select max(l.vdate), 'Journal', count(distinct l.guid)||' journal'||case when count(distinct l.guid)=1 then '' else 's' end, l.ledger, l.ledger, null, round(sum(l.debit),2),
  count(distinct l.guid)||' knock-off journal'||case when count(distinct l.guid)=1 then '' else 's' end||' on this ledger, total '||round(sum(l.debit),2)||
  '; '||count(distinct case when trim(l.narration)='' then l.guid end)||' with no narration. Largest: '||
  arg_max(l.vno, l.debit)||' of '||strftime(arg_max(l.vdate, l.debit),'%d-%m-%Y')||', '||round(max(l.debit),2)||'.'
from v_lines l where l.guid in (select guid from aman_knockoff) and l.guid not in (select guid from staff_voucher)
group by l.ledger order by sum(l.debit) desc, l.ledger;

-- @check TX6 | AMAN | Service bought from abroad with no reverse-charge GST
-- GRN remark (F27): "This entry was posted on 24 October 2026, whereas the return for September was filed on 20 October.
-- Therefore, the reverse charge was paid in November 2026 (included in the 3B of October 2026)."
-- Test: the Apr-Oct 2026 day book has no reverse-charge line for these bills up to 31-10-2026. The check now (1) searches the
-- whole file after the bill for a reverse-charge entry on the same payee, and (2) finds the payment date, because the month
-- in which the tax falls due depends on it: s.13(3) of the CGST Act, 2017, applied to integrated tax by s.20 of the IGST Act, 2017.
with v as (select guid, any_value(vdate) vdate, any_value(vtype) vtype, any_value(vno) vno, any_value(narration) nar,
  max(case when cls in ('CREDITOR','OTHER_BS','BANK_CASH') and amount>0 then ledger end) payee,
  string_agg(distinct case when cls in ('OVERHEAD','DIRECT_COST') then ledger end, ' | ' order by case when cls in ('OVERHEAD','DIRECT_COST') then ledger end) exp,
  -sum(case when cls in ('OVERHEAD','DIRECT_COST') then amount else 0 end) base,
  sum(case when ledger ilike 'REVERSE CHARGED%' then 1 else 0 end) n_rcm,
  sum(case when ledger in ('Input IGST','Input CGST','Input SGST') then 1 else 0 end) n_itc
  from v_lines group by guid),
c as (select * from v where base > 1000 and n_rcm=0 and n_itc=0
  and exp not similar to '.*(SHORT|BANK CHARGES|Booking.com|Discount|Write Off|OUTWARD REMITTANCE|HOTEL BEDS|compensation).*'
  and coalesce(payee,'') not ilike '%expedia%'
  and not regexp_matches(nar, '(?i)\btravel\b|\bvisa\b')
  and regexp_matches(coalesce(payee,'')||' '||nar, '(?i)\b(EURO?|USD|GBP|SGD)\b|foreign spend|\bLLC\b|\bOU\b|GMBH|DUBLIN|PARIS|GERMANY|SAN FRANCISCO')),
rc as (select c.guid, min(a.vdate) rcm_date from c join lines_all a on a.ledger = c.payee and a.guid <> c.guid and a.vdate >= c.vdate
  where a.guid in (select guid from lines_all where ledger ilike 'REVERSE CHARGED%') and not regexp_matches(c.payee, '(?i)\bcard\b') group by 1),
pay as (select c.guid, min(a.vdate) pay_date from c join lines_all a on a.ledger = c.payee and a.guid <> c.guid and a.vdate >= c.vdate
  and a.amount < 0 and abs(abs(a.amount) - c.base) <= 1 where not regexp_matches(c.payee, '(?i)\bcard\b|provision') group by 1)
select c.vdate, c.vtype, c.vno, c.payee, c.exp, null, round(c.base,2),
  case when rc.rcm_date is not null then 'RESULT: Reverse charge booked later, on '||strftime(rc.rcm_date,'%d-%m-%Y')||', not with the bill. Check it covers this bill and falls in the right return. '
       when (select count(*) from lines_all a where a.ledger ilike 'REVERSE CHARGED IGST%' and a.amount > 0 and a.vdate > (select period_end from per)) = 0
         then 'RESULT: No reverse-charge entry with the bill. The file holds no reverse-charge IGST posting for any supplier after '||strftime((select period_end from per),'%d-%m-%Y')||', so a later entry can be neither confirmed nor ruled out from this file: obtain the voucher. '
       else 'RESULT: No reverse-charge entry for this payee in the file after the bill (entries up to '||strftime((select max(vdate) from lines_all),'%d-%m-%Y')||'). ' end||
  case when regexp_matches(coalesce(c.payee,''), '(?i)\bcard\b') then 'Paid by card on '||strftime(c.vdate,'%d-%m-%Y')||', so the tax falls due in the return for '||strftime(c.vdate,'%b-%Y')||'. '
       when pay.pay_date > (select period_end from per) then 'Paid on '||strftime(pay.pay_date,'%d-%m-%Y')||', after the period, so the tax falls due in the return for '||strftime(pay.pay_date,'%b-%Y')||': not late in this period, follow up in that return. '
       when pay.pay_date is not null then 'Paid on '||strftime(pay.pay_date,'%d-%m-%Y')||', so the tax falls due in the return for '||strftime(pay.pay_date,'%b-%Y')||'. '
       else 'No payment found in the file: the tax falls due on payment, or on the date immediately following sixty days from the supplier''s invoice date, whichever is earlier. ' end||
  'IGST at 18% would be '||round(0.18*c.base,2)||'. Bill: '||left(replace(c.nar,chr(9),' '),90)
from c left join rc using(guid) left join pay using(guid);

-- @check DP1 | AMAN | Same bank or card reference and amount on more than one voucher (new: meeting 04-Dec-2026)
-- Aman: its bank narrations read "05-09-2026<tab>NEFT O/W-...<tab>YESCX62480007389<tab>100,000.00" (date, text, bank reference,
-- amount). The common pattern does not read that layout, so the check was testing only the gateway orders. The layout is added here.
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
    nullif(regexp_extract(n, '(?:^|\s)[0-9]{2}-[0-9]{2}-[0-9]{4}\t[^\t]*\t([A-Za-z0-9]{10,})\t', 1), ''),
    nullif(regexp_extract(n, '(?i)\bch(?:q|eque)\.?\s*(?:no\.?)?\s*:?\s*([0-9]{5,})', 1), '')) bref from v),
d as (select bref, tot, count(*) k, string_agg(vtype||' '||vno||' ('||strftime(vdate,'%d-%m-%Y')||')', '; ' order by vdate, vno) lst
  from t where bref is not null and tot > 0 and guid not in (select guid from staff_voucher) group by bref, tot having count(*) > 1),
x as (select t.*, d.k, d.lst, row_number() over (partition by t.bref, t.tot order by t.vdate, t.vno) rn from t join d using(bref, tot))
select vdate, vtype, vno, party, null, bk, case when rn > 1 then tot end,
  case when rn = 1 then 'First voucher' else 'Copy '||(rn-1) end||' of reference '||bref||' for '||tot||', which is on '||k||' different vouchers: '||left(lst,300)||
  '. Check the bank or card statement: was the money received or paid once or '||k||' times? If once, the later voucher is a duplicate.'
from x order by bref, rn;
