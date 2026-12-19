# References

Retrieved 2026-12-19. Primary product documentation is separated from community evidence and repository-design references.

## Microsoft and OfficePLUS material

1. [OfficePLUS — About us](https://www.officeplus.cn/footerlinks/aboutus/). States that OfficePLUS is produced by Microsoft and that the website is operated by 成都艾斯莱德网络科技有限公司.
2. [OfficePLUS — Membership](https://www.officeplus.cn/premium/). Documents paid membership benefits including templates, AI features, and design assets.
3. [Microsoft Support — Office options, General tab](https://support.microsoft.com/en-us/office/foundations-experiences/office-options-the-general-tab). Documents the Start screen checkbox and normal interface options.
4. [Microsoft Learn — In-product recommendations in Office](https://learn.microsoft.com/en-us/microsoft-365-apps/privacy/in-product-recommendations). States that Office may show recommendations about products or services and that consumer offers can be personalized with permission.
5. [Microsoft Support — Personalized offers and discounts based on how you use Office](https://support.microsoft.com/en-gb/privacy/personalized-offers-and-discounts-based-on-how-you-use-office). Explains how to disable personalization through Account privacy and explicitly notes some non-personalized offers may remain.

## Community evidence used as evidence, not as an API contract

1. [Microsoft Q&A — OfficeClickToRun repeatedly installing OfficePLUS](https://learn.microsoft.com/zh-cn/answers/questions/6023435/officeclicktorun-exe-office-plus). The question author accepted the `HKLM\SOFTWARE\Microsoft\MSOfficePLUS\InstallSuccess` workaround. The page labels its linked source as third-party and shows a non-Microsoft disclaimer.
2. [Microsoft Q&A — OfficePLUS pop-up after uninstalling](https://learn.microsoft.com/zh-cn/answers/questions/5444042/office-office-plus-word-excel-office-plus). Records the paths and behavior reported by affected Office users.
3. [Microsoft Q&A — OfficePLUS as an add-in distributed with Office](https://learn.microsoft.com/zh-cn/answers/questions/5355652/2021-office-plus-word-plus-pdf). Microsoft forum answer describes OfficePLUS as an Office add-in and a paid template service.

The repository does not claim that these Q&A posts are official product documentation. The native search limitation is recorded in [INVESTIGATION.md](INVESTIGATION.md).

## Repository design references

1. [Raphire/Win11Debloat](https://github.com/Raphire/Win11Debloat) — modular PowerShell cleanup project with quick/traditional/advanced usage, regfiles, tests, issue templates, security policy, and workflows.
2. [ChrisTitusTech/winutil](https://github.com/ChrisTitusTech/winutil) — Windows utility with an explicit Administrator requirement, Quick Start, modular functions/config/docs, and CI/release infrastructure.
3. [xM4ddy/OFGB](https://github.com/xM4ddy/OFGB) — small single-purpose Windows registry tweak tool with a concise problem statement, credits, downloads, build notes, and contribution section.
4. [Disassembler0/Win10-Initial-Setup-Script](https://github.com/Disassembler0/Win10-Initial-Setup-Script) — archived PowerShell customization project whose contribution guidance emphasizes repeatability, revert functions, registry safety, presets, and transcript logging.

GitHub API metadata and root trees for these repositories were inspected on 2026-12-19. The resulting analysis is in [DESIGN.md](DESIGN.md).
