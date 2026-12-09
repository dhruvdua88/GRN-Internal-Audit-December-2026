-- GRNCONNECT DMCC: the company's own internal audit checks.
--
-- A check written here with the same ID replaces the common one (ia_config/ia_checks.sql) for DMCC only. Aman and INC never read this file.
-- Source: adversarial review of the September 2026 DMCC report against the Apr-Oct 2026 day book (09-12-2026). GRN's own remarks on
-- the DMCC checks are still awaited; when they arrive, add them here.

-- @check BP3 | DMCC | Trading income or cost with no booking reference
-- Three kinds of line are left out for DMCC, because they are not entries that lack a booking number:
--   1 card-fee invoices of the INV2627DMCCCF/ series (the common exclusion looks for "Manual ... CC", which these do not say)
--   2 monthly accrual journals on the PLB, Tech Platform and Commission ledgers, which cannot belong to one booking
--     (they stay on the large-journal and month-end sheets)
--   3 ORC reversal journals whose narration is the supplier's itinerary number: that number is the reference of exactly one
--     purchase on the same supplier, so the booking is known
select vdate, vtype, vno, party, ledger, null, amount, 'No GRN / BID / invoice reference in the narration' from v_lines l
where booking_key is null and cls in ('REVENUE','OTHER_DIRECT_INCOME','SUPPLIER_COST','DIRECT_COST') and abs(amount) >= 1
  and not regexp_matches(ledger, '(?i)deposit discount|bank charges|gateway')
  and not regexp_matches(narration, '(?i)\bManual\b.*\bCC\b|GATEWAY EBZ|\bCC - ')
  and not (regexp_matches(party, '(?i)grn ?connect') and regexp_matches(narration, '(?i)platform usage|business support'))
  and vno not like 'INV2627DMCCCF/%'
  and not (vclass='JOURNAL' and regexp_matches(ledger, '(?i)^PLB|^Tech Platform|^commission'))
  and not exists (select 1 from (select distinct trim(vref) conf, party from lines_all
                                 where vtype in ('Online Purchase','Purchase') and length(trim(vref)) >= 9) c
                  where c.party = l.party and c.conf = regexp_extract(l.narration, '(?:^|[ ,])([0-9]{12,14})(?:[ ,]|$)', 1));
