# RICS NRM1 Group Elements and Mapping Notes

## Group elements (building works)

| Code | Group element | Typical elements (map sub-element codes as `group.element`) |
| :-- | :-- | :-- |
| 0 | Facilitating works | 0.1 toxic or hazardous material removal, 0.2 major demolition works, 0.3 temporary support to adjacent structures, 0.4 specialist groundworks, 0.5 temporary diversion works, 0.6 extraordinary site investigation works |
| 1 | Substructure | 1.1 substructure (foundations, basement excavation, basement retaining walls, ground floor construction) |
| 2 | Superstructure | 2.1 frame, 2.2 upper floors, 2.3 roof, 2.4 stairs and ramps, 2.5 external walls, 2.6 windows and external doors, 2.7 internal walls and partitions, 2.8 internal doors |
| 3 | Internal finishes | 3.1 wall finishes, 3.2 floor finishes, 3.3 ceiling finishes |
| 4 | Fittings, furnishings and equipment | 4.1 general fittings, domestic fittings, signs, works of art, non-mechanical and non-electrical equipment |
| 5 | Services | 5.1 sanitary installations to 5.14 builder's work in connection with services |
| 6 | Prefabricated buildings and building units | 6.1 complete buildings and building units |
| 7 | Work to existing buildings | 7.1 minor demolition and alteration works to 7.6 |
| 8 | External works | 8.1 site preparation works, 8.2 roads, paths, pavings and surfacings, 8.3 soft landscaping, 8.4 fencing, 8.5 site and street furniture, 8.6 external drainage, 8.7 external services, 8.8 minor building works and ancillary buildings |

## Add-ons (markups cascade)

NRM1 order of the add-ons: 9 main contractor's preliminaries, 10 main contractor's overheads and profit,
11 project / design team fees, 12 other development / project costs, 13 risk allowances, 14 inflation.
Real cost plans often use a house sequence instead (for example contingency before OH&P). Never assume either:
enter each add-on in the `markups` list in the order and on the base the cost plan states, for example
`{"code": "13", "pct": "5", "base": ["WORKS", "9"]}`.

## Mapping rules the agent must apply (and confirm with the Engineer when unclear)

- Consultants frequently park basement construction, incoming services and party wall works in an
  "Abnormals / Provisionals" tab. For NRM1 benchmarking move basement excavation and retaining walls to group 1,
  incoming mains to 8.7, and facilitating items such as party wall or temporary support works to group 0.
- Builder's work in connection with services belongs to group 5 (5.14), not to the element it serves.
- GIFA: when only square feet are given, convert with 0.09290304 m2 per ft2 and record the conversion as an EITL fact.
  Published plans sometimes use 0.0929, which moves the cost per m2 by about 0.005 percent.
- Group subtotals in published plans are often display-rounded; reconcile to the stated works total, and record any
  one-unit rounding line explicitly instead of hiding it.
