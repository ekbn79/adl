# ADL Landside & Access Platform: concept summary

## Recommendation
Build one platform for parking and access control. Start with ANPR parking at Kamuzu (KIA) and Chileka,
and tie the biometric and access-control spend to approval of a security charge.

## Scope
- **Smart parking and ANPR:** plate-as-ticket entry/exit, pay-on-foot and pay-at-exit, pre-booking portal, app and USSD, mobile money (Airtel Money, TNM Mpamba) and card, dynamic pricing within board-approved bands, account parking for taxis, tenants and corporates.
- **Terminal access:** biometric e-gates (IATA boarding pass + face) at security entry and boarding, with a staffed fallback lane at each gate.
- **Staff and restricted zones:** one RFID smart ID card, biometric second factor at critical doors, UHF tag + ANPR + card at airside vehicle gates, time-bound permits.
- **Out of scope:** immigration e-gates, perimeter intrusion detection (option), CCTV renewal.

| Site | Phase | Parking lanes | Bays | E-gates | Doors | Vehicle gates |
| --- | --- | --- | --- | --- | --- | --- |
| KIA | 1 | 8 | 800 | 4 | 60 | 2 |
| Chileka | 1 | 4 | 400 | 2 | 30 | 1 |
| Mzuzu | 2 | 2 | 100 | 0 | 12 | 1 |
| Karonga, Likoma | 2 | 0 | 0 | 0 | 18 | 2 |

## Option: Mobipeya mobile scan-to-pay
Drivers scan a QR code (static on bay signs, kiosks and forecourt; dynamic on each pay-at-exit screen) with the Mobipeya app,
confirm plate and fee with their PIN, and the signed confirmation marks the session paid so the barrier lifts on the plate read
within a 15-minute grace period. Also usable for stay extensions, pre-bookings, permits and ID card fees.
Cost about USD 39,000 loaded (integration USD 25,000, QR signage USD 6,000); off in the base case, switch on the Inputs sheet.
Mobipeya's API, merchant fees and Reserve Bank of Malawi authorisation must be confirmed with the provider (risk R19).

## Architecture
Channels (web/app, USSD, airlines, payment rails) -> **ADL-built platform** (APIs and events, pricing and payments hub,
identity and permits, ops console and BI) -> bought engines (PARCS/ANPR, PACS, e-gate biometrics, VMS) -> field devices
-> infrastructure (KIA primary, Chileka DR, dual-carrier network, UPS + solar, SIEM).
Standards: ONVIF, OSDP, IATA BCBP, ISO/IEC 30107 PAD, PCI DSS, REST APIs; ADL owns all data.

## Capital cost (USD, loaded incl. install, PM and 15% contingency)
| Segment | Total |
| --- | --- |
| Parking and ANPR | 1,102,000 |
| Access control and e-gates | 1,977,700 |
| Shared platform | 1,517,700 |
| **Total** | **4,597,400** |

## Returns (12% discount, 10 operating years)
| Case | NPV | IRR | Payback |
| --- | --- | --- | --- |
| Base, no new charges | -4,259,000 | negative | after 2037 |
| Base + USD 1 security charge | -1,947,000 | 1.8% | 2037 |
| Base + security and precinct charges (recommended) | -387,000 | 10.2% | 2035 |
| Upside + both charges | +1,593,000 | 19.1% | 2032 |
| Conservative + security charge | -4,273,000 | negative | after 2037 |

Break-even security charge for the access-control case alone: about USD 1.55 per departing passenger.

## Top risks (before mitigation)
Kwacha depreciation (16), power outages (16), charges not approved (15), biometric data protection (15),
cyber attack (15). Full register of 18 risks with owners and residual scores in the workbook.

## Roadmap
1. Mobilise, Jan-Mar 2027: traffic survey, DPIA, market sounding, charge consultations. **Gate 1: invest.**
2. Tender and KIA pilot, Apr-Dec 2027. **Gate 2: 97% plate reads, 95% exits matched.**
3. Phase 1 live at KIA and Chileka, Jan-Sep 2028. **Gate 3: targets met, charges approved.**
4. Phase 2 regional sites, dynamic pricing, precinct charge, Oct 2028-2029.
