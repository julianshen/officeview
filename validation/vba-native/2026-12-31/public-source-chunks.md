# Public VBA source checks at compressed chunk boundaries

These checks cover source inspection only. No downloaded VBA ran. They add zero native observations to the owner-controlled workflow benchmark.

## Reproductions

The [earlier display check](V53.md) accepted an unused zero flag only at the end of a compressed stream. Pressure Loss Calculator has seven such flags before later chunks, and Extract Comments has one. In each case, the preceding token group was complete and the chunk had produced exactly 4,096 bytes. Ignoring the final flag of that chunk emits no bytes. The next chunk starts with its own header and copy history.

I compared displayed source with the authors' separate exports at the workbook revisions below. I normalized line endings, removed VBA Attribute lines and trimmed outer whitespace.

- All 14 [pressure calculator exports](https://github.com/DrTol/pressure_loss_calculator-Excel/tree/be87f781d4e3f01facc68693071bb5c5037dcd7e/Modules-UDFs) matched, including the long zXSteam module.
- The [comments extractor](https://github.com/mauroemartinez/VBA-extract-comments-function/blob/fc74ac800d99fdbbf19218a2ee12b49833e87b81/VBA-comment-extractor.bas) differed in identifier capitalization on ten lines. The [test module](https://github.com/mauroemartinez/VBA-extract-comments-function/blob/fc74ac800d99fdbbf19218a2ee12b49833e87b81/tests/PruebasExtractor.bas) differed in one comment naming the example file.

## Read-only comparison

The first four workbooks were the original sample. Ten further examples came from seven other repositories. All 14 were inspected locally from pinned revisions with MIT licenses. No workbook or VBA source is included here.

For each package I loaded the workbook with the cached value policy, read the detected VBA project and compared `readProject(bytes)` against main at `20c63b2e`. Counts are decoded modules. Four projects were already readable and retained identical module digests. The display reader now reads 274 modules across 14 projects. Strict source parsing with `readProject(bytes, true)` was unchanged in all cases. A strict parse alone does not establish execution eligibility.

| Workbook at tested revision | Before | After | Strict before and after |
| --- | ---: | ---: | ---: |
| [VBA FastExcelUDFs_DEMO.xlsm](https://github.com/cristianbuse/VBA-FastExcelUDFs/blob/350457dd36b86f8b3507252677e1b995cca2c583/VBA%20FastExcelUDFs_DEMO.xlsm) | 5 | 5 | 5 |
| [InvestmentFunctions.xlsm](https://github.com/OlegPyatakov/InvestmentFunctions/blob/13df704e517e3896768ff0253cbfa12cc87ddc5d/InvestmentFunctions.xlsm) | 12 | 12 | Rejected |
| [examplePressureLoss&RoughnessConverters.xlsm](https://github.com/DrTol/pressure_loss_calculator-Excel/blob/be87f781d4e3f01facc68693071bb5c5037dcd7e/examplePressureLoss%26RoughnessConverters.xlsm) | Rejected | 21 | Rejected |
| [example/comments-example.xlsm](https://github.com/mauroemartinez/VBA-extract-comments-function/blob/fc74ac800d99fdbbf19218a2ee12b49833e87b81/example/comments-example.xlsm) | Rejected | 8 | Rejected |
| [specs/VBA-JSON - Specs.xlsm](https://github.com/VBA-tools/VBA-JSON/blob/06b6c45a2e8086a7a761f00bead7460852d6b602/specs/VBA-JSON%20-%20Specs.xlsm) | Rejected | 10 | Rejected |
| [specs/VBA-Dictionary - Specs.xlsm](https://github.com/VBA-tools/VBA-Dictionary/blob/757aea9207648821dfc0c382c4a5431836749c3e/specs/VBA-Dictionary%20-%20Specs.xlsm) | Rejected | 10 | Rejected |
| [specs/VBA-UTC - Specs.xlsm](https://github.com/VBA-tools/VBA-UTC/blob/122928ec2062e13a73333d3d00f3a8cc73f04304/specs/VBA-UTC%20-%20Specs.xlsm) | Rejected | 9 | Rejected |
| [examples/VBA-Web - Example.xlsm](https://github.com/VBA-tools/VBA-Web/blob/9dbcc751d177099f20c96c5ee332ec10ef47423c/examples/VBA-Web%20-%20Example.xlsm) | Rejected | 40 | Rejected |
| [specs/VBA-Web - Specs.xlsm](https://github.com/VBA-tools/VBA-Web/blob/9dbcc751d177099f20c96c5ee332ec10ef47423c/specs/VBA-Web%20-%20Specs.xlsm) | Rejected | 37 | Rejected |
| [specs/VBA-Web - Specs - Async.xlsm](https://github.com/VBA-tools/VBA-Web/blob/9dbcc751d177099f20c96c5ee332ec10ef47423c/specs/VBA-Web%20-%20Specs%20-%20Async.xlsm) | Rejected | 18 | Rejected |
| [src/DemoStudy.xlsm](https://github.com/jlandgre/VBA_Project_Starter/blob/7532b5376c1bc0a74fe293aefcb6f054c29082c3/src/DemoStudy.xlsm) | 14 | 14 | Rejected |
| [tests/tests_DemoStudy.xlsm](https://github.com/jlandgre/VBA_Project_Starter/blob/7532b5376c1bc0a74fe293aefcb6f054c29082c3/tests/tests_DemoStudy.xlsm) | Rejected | 14 | Rejected |
| [WealthFinPilot_v3.0.xlsm](https://github.com/WealthFinPilot/Financial-management-tool/blob/74a0d83053d9dd4bc17c059a59bcefa37e6e2bdf/WealthFinPilot_v3.0.xlsm) | Rejected | 42 | Rejected |
| [Financial Planning Tool.xlsm](https://github.com/ManagementMO/VBA-Financial-Planning-Tool/blob/a10cd2bca2280ff433621f40dea1ee3d370df655/Financial%20Planning%20Tool.xlsm) | 34 | 34 | Rejected |

The separate [Apache POI replay](V52.md) still found 13 readable projects with 51 modules and one withheld project. The strict reader still accepted nine projects.
