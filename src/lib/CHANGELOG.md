# PnP Framework Changelog

*Please do not commit changes to this file, it is maintained by the repo owner.*

All notable changes to this project will be documented in this file.

The format is based on [Keep a Changelog](http://keepachangelog.com/en/1.0.0/).

## 1.23.0 - unreleased

### Added

- Support for .NET 11.0 [#1339](https://github.com/pnp/pnpframework/pull/1339) [gautamdsheth - Gautam Sheth]

### Changed

- Dropped .NET 8.0 and .NET 9.0 support as they're not supported anymore [#1339](https://github.com/pnp/pnpframework/pull/1339) [gautamdsheth - Gautam Sheth]
- Changed the `Text` property of the provisioning schema classes `PreferencesParameter`, `TeamTemplate` and `Theme` from `string[]` to `string` so theme palettes and Teams JSON templates keep their whitespace on .NET 11 [#1339](https://github.com/pnp/pnpframework/pull/1339) [gautamdsheth - Gautam Sheth]
- Building the solution now requires the .NET 11.0 SDK and Visual Studio 2026 version 18.12 or later [#1339](https://github.com/pnp/pnpframework/pull/1339) [gautamdsheth - Gautam Sheth]
- Improved rich-text conversion fidelity [#1328](https://github.com/pnp/pnpframework/pull/1328) [#1327](https://github.com/pnp/pnpframework/pull/1327) [YifengMao - Yifeng]
- Fixed client-side component lookup and Contact web-part modernization for unconfigured contacts and missing email addresses [#1331](https://github.com/pnp/pnpframework/pull/1331) [#1330](https://github.com/pnp/pnpframework/pull/1330) [#1329](https://github.com/pnp/pnpframework/pull/1329) [YifengMao - Yifeng]
- Improved modernization warnings for nonmatching list-view fallbacks and publishing failures, retaining returned server errors [#1334](https://github.com/pnp/pnpframework/pull/1334) [#1333](https://github.com/pnp/pnpframework/pull/1333) [YifengMao - Yifeng]
- Fixed NoScript guards: respect tenant property-bag override, exempt SPFx custom actions #1227 [nicolaor - Rene Nicolao]
- Added the missing Office 365 geography codes #1259 [svermaak - svermaak]

## [1.22.0]

### Changed

- Added CK5 inline-image modernization with external HTTPS image ingestion [#1294](https://github.com/pnp/pnpframework/pull/1294) [YifengMao - Yifeng]
- Improved rich-text conversion fidelity [#1325](https://github.com/pnp/pnpframework/pull/1325) [#1324](https://github.com/pnp/pnpframework/pull/1324) [#1323](https://github.com/pnp/pnpframework/pull/1323) [#1322](https://github.com/pnp/pnpframework/pull/1322) [#1321](https://github.com/pnp/pnpframework/pull/1321) [#1319](https://github.com/pnp/pnpframework/pull/1319) [#1318](https://github.com/pnp/pnpframework/pull/1318) [#1317](https://github.com/pnp/pnpframework/pull/1317) [#1315](https://github.com/pnp/pnpframework/pull/1315) [#1314](https://github.com/pnp/pnpframework/pull/1314) [#1312](https://github.com/pnp/pnpframework/pull/1312) [#1311](https://github.com/pnp/pnpframework/pull/1311) [#1310](https://github.com/pnp/pnpframework/pull/1310) [#1308](https://github.com/pnp/pnpframework/pull/1308) [YifengMao - Yifeng]
- Improved web-part fidelity: preserved unresolved wiki web-part content [#1316](https://github.com/pnp/pnpframework/pull/1316), MediaWebPart mappings [#1307](https://github.com/pnp/pnpframework/pull/1307), Picture Library Slideshow and Page Viewer control data [#1304](https://github.com/pnp/pnpframework/pull/1304), and incomplete Summary Links entries [#1299](https://github.com/pnp/pnpframework/pull/1299) [YifengMao - Yifeng]
- Extended built-in layout support for `WelcomeTOC.aspx` [#1295](https://github.com/pnp/pnpframework/pull/1295), `RollupPage` and `CuratedRollupPage` [#1298](https://github.com/pnp/pnpframework/pull/1298), document-workspace, project-site, Document Center, and basic-page layouts [#1300](https://github.com/pnp/pnpframework/pull/1300) [YifengMao - Yifeng]
- Enhanced modernization preflight checks by rejecting unsupported cross-Web targets in the same site collection [#1313](https://github.com/pnp/pnpframework/pull/1313) and requiring Site Pages for eligible in-place publishing and Enterprise Wiki transformations [#1303](https://github.com/pnp/pnpframework/pull/1303) [YifengMao - Yifeng]
- Normalized same-site page transformation state while preserving explicit target folders and page naming options [#1309](https://github.com/pnp/pnpframework/pull/1309) [YifengMao - Yifeng]
- Added opt-in Enterprise Wiki modernization with compatible category/rating metadata migration via `EnableEnterpriseWikiCapabilities` (default `false`), reusing existing site columns; optional sidebar insertion via `IncludeEnterpriseWikiSidebar` requires destination renderer support [#1293](https://github.com/pnp/pnpframework/pull/1293) [YifengMao - Yifeng]
- Fixed page transformation failures for missing embedded documents by retaining their original references, returning empty metadata, and logging a warning [#1292](https://github.com/pnp/pnpframework/pull/1292) [YifengMao - Yifeng]
- Added opt-in in-place publishing page transformation within the same Web via `PublishingPageTransformator.CreateInPlace`, preserving the source publishing page [#1290](https://github.com/pnp/pnpframework/pull/1290) [TaoziZ03 - Tianyi Tao]
- Fixed page transformation target name normalization, missing-image mapping defaults, and root web metadata loading [#1290](https://github.com/pnp/pnpframework/pull/1290) [TaoziZ03 - Tianyi Tao]
- Enabled Provisioning of Shared Teams Channels #1128 [singingknight - Per Jakobsen]
- Updates JSON control data handling for web parts #1277 [magarma - Miguel Angel García Martínez]
- Fixed template provisioning so there is an option if pages should be extracted as Published or not #1275 [Magnus-K-work - Magnus-K-work]
- Fixed detection of both unpublished and published news pages in page template extraction. #1270 [Magnus-K-work - Magnus-K-work]
- Fixed missing ContentTypeId when extracting list and library data from a sub site #1253 [gszdev - gszdev]
- Fixed FieldRef not exported when hidden in Content‑Type–Enabled list #1249 [wuxiaojun514 - wuxiaojun514]

## [1.21.0]

### Changed

- Updates AngleSharp to 1.5.2 and AngleSharp.Css to 1.0.0. [Adam-IT - Adam Wójcik]
- Fix ListUserDelta throwing on a null delta token and never returning one [svermaak]
- Make the provisioning field XML cache thread safe- #1257 [svermaak]
- Stop forcing a legacy TLS preference on net10.0 [svermaak]
- Keep ListInstance DataSource across a template round trip- #1261 [svermaak]

## [1.20.0]

### Added

### Changed

- Bumped MSAL.NET to 4.85.2 #1245
- Added support for DelosCloud, BleuCloud and GovSGCloud environment to support sovereign clouds #1245 [gautamdsheth - Gautam Sheth]
- Fixed empty section issue deployed from XML-Template #1179 [czullu - Christian Zuellig]
- Fixed Owner/Member add and delete issue #1247 [singingknight - Per Jakobsen] 

## [1.19.0]

### Added

- Support for .NET 10.0
- Provisioning engine support for flexible sections on pages #1159 [czullu - Christian Zuellig]

### Changed

- Moved to version 9.0.0 of System.Text.Json for the .NET Standard build [jansenbe - Bert Jansen]
- Removed the dependency on Microsof.Graph packages #1003 [quails4Eva]
- Fixed exception when trowing error message in page transformation #1158 [AlanJinTS - Yihua Jin]
- Safely handle null footer DisplayName in ProvisionObjects to avoid REST API failure #1161 [vascoazevedo08 - Vasco Azevedo]
- Fixed exporting vertical section controls with wrong Column #1232 [nicolaor - Rene Nicolao]

## [1.18.0]

### Added

- Support for .NET 9.0 [jansenbe - Bert Jansen]
- Support for Rate-Limiting in the PnP Framework + unifiqation of the throttling implementation for all http requests made [jansenbe - Bert Jansen]

### Changed

- Removed references to the PnP Management Shell app (`31359c7f-bd7e-475c-86db-fdb8c937548e`) [jansenbe - Bert Jansen]
- Fix check for HeaderTypes as new PageTitle WebPart in OneColumnFullWIth is not always in first section #1066 [czullu - Christian Zuellig]
- Updated assembly versions #1073 [gautamdsheth - Gautam Sheth]
- Removed dependecy on Microsoft.AspNetCore.StaticFiles #1088 [jansenbe - Bert Jansen]
- PageTitle WebPart can be on any position #1102 [czullu - Christian Zuellig]
- Replacing hard coded user information list value with instance that should resolve regardless of the language of the site #1097 [koenzomers - Koen Zomers]
- Fix hidding underlying error when authentication using Azure ACS fails #1121 [koenzomers - Koen Zomers]

## [1.17.0]

### Added

### Changed

- Update AuthenticationManager.cs for GCC (ie UsGovernment) Regions #1047, #1048 [SteveWinward - Steve Winward]
- Updated pages export logic to support the new page header model via full width page header web part [czullu - Christian Zuellig]
- Bump System.Text.Json versions [jansenbe - Bert Jansen]

## [1.16.0]

### Added

- Support for using Managed Identity with PnP Framework #1002 [koenzomers - Koen Zomers]
- Added additional parameters to M365 Group creation to support setting SharePoint site URL, LCID, HubSiteId and SiteDesignId #1026 [gautamdsheth - Gautam Sheth]
- Improve Managed Identity token acquisition process to use built-in methods which are more reliable. #1027 [gautamdsheth - Gautam Sheth]

### Changed

- Optimizations to "TokenParser" performance #964 [fzbm - Florian Zink]
- Added support for vanity URLs in the `GetSitePropertiesById` extension method #1012 [koenzomers - Koen Zomers]
- Bumped version of Microsoft.Identity.Client package version to 4.61.1 #1014, #1023 [gautamdsheth - Gautam Sheth]
- Fix issue in ConfigureOnPremisesContext causing 403 forbidden responses on on-premise environments #1011 [nathan-swannet - Nathan Swannet]
- Fix "The request was already sent" error when getting app metadata (using AppManager) #896 [JoaoCruz2001 - João Cruz]
- Fix issue in `DisableRequestAccess` method where we were unable to properly set disable access request email. [luismanez- Luis Manez]
- Fix issue in Azure ACS auth for `AuthenticationManager` #1022 [dohly]

## [1.15.0]

### Added

- Add ListDeletedUsers method to UsersUtility #956 [wilecoyotegenius - Konrad K.]

### Changed

- Add Site Collection App Catalog fields to BuilIinFieldId enum #952 [wilecoyotegenius - Konrad K.]
- Upgrade to version 6.35.0 of System.IdentityModel.Tokens.Jwt #962 [eduardpaul - Eduard Paul]
- Viva Announcement Library resulted in two pages libraries #975 [nils-a - Nils Andresen]
- Fixed the GUID strings #969 [nils-a - Nils Andresen]
- Improved list information in template MD conversion #989 [JGemkow - John Gemkow]

## [1.14.0]

### Added

- Added Stream and XML option to load Tenant template #918 [koenzomers - Koen Zomers]
- Implement adding labels to terms #934 [koskila - Antti K. Koskela]
- Support for .NET 8.0 [jansenbe - Bert Jansen]

### Changed

- Added localization for modern audience fields #906 [nils-a - Nils Andresen]
- Added support for setting TimeZoneId when creating a new site collection #907 [mmi-wp Mikkel Bukholt Mikkelsen]
- Fixed non-taxonomy default folder values cause error when generating a provisioning template #915 [JakeStanger - Jake Stanger]
- Removing the accents and unallowed characters when creating modern non group connected sites #922 [gautamdsheth - Gautam Sheth]
- Added support for users utility in the other cloud environments #924 [gautamdsheth - Gautam Sheth]
- Fixed occasional crash when setting default values #926 [JakeStanger - Jake Stanger]
- Escape apostrophe in alias before calling DirectorySession/Group method #933 [magarma - Miguel Angel García Martínez]
- Fixed unable to set column defaults on library root #947 [JakeStanger - Jake Stanger]

## [1.13.0]

### Added

### Changed

- Updated exception message in provisioning of Teams [erwinvanhunen - Erwin van Hunen]
- Updated team provisioning to require less permissions if AllowToAddGuest setting is not specified in template [erwinvanhunen - Erwin van Hunen]
- Set Webpart Title and Description during page creation #868 [magarma - Miguel Angel García Martínez]
- Adding support for content types hidden in the export at list level. #882 [roberAlb - Roberto Ramon]
- Fix Azure environment issue for non-commercial clouds in create team site #885 [gautamdsheth - Gautam Sheth]

## [1.12.0]

## Added

- Added UndoCheckOutFile extension #842 [rompenar - Arnaud ROMPEN]
- Custom Azure environments are supported via using the `AzureEnvironment.Custom` enviroment + setting the custom Graph authority and Azure AD login endpoint [jansenbe - Bert Jansen]

## Changed

- When `PnPContext` is created with a existing, externally provided, `IPnPContextFactory` then this `IPnPContextFactory` will be used for all PnP Framework internal `PnPContext` creations [jansenbe - Bert Jansen]
- Fix ViewTypeKind property being ignored when provisioning views #816 [jackpoz - Giacomo Pozzoni]
- Fix page transformation asset transfer when source asset url contains characters that are encoded [jansenbe - Bert Jansen]
- Updated build script to support .NET 7 #824 [stokuri - Suman Tokori]
- Added optionally providing BCC addresses to send a mail #823 [koenzomers - Koen Zomers]
- Centralize the logic to get and validate the Admin Center URL [jansenbe - Bert Jansen]
- No hardcoded references anymore to graph.microsoft.com and *.microsoftonline.com to help with supporting non default cloud environments [jansenbe - Bert Jansen]
- Dropped .NET 5 support as it's not supported anymore [jansenbe - Bert Jansen]
- Chars ' and . are allowed in alias and urls #834 [magarma - Miguel Angel García Martínez]
- Cast TaxonoxyField with appropriate method from web context #831 [BollietMZK - Jerome Bolliet]
- Skip setting DefaultColumnValues if there are none specified in the provisioning template #840 [jackpoz - Giacomo Pozzoni]
- When a `PnPContext` (for using PnP Core SDK) is created from a `ClientContext` we now adhere to the set Azure configuration (graph URL, login URL) [jansenbe - Bert Jansen]
- When a `ClientContext` (for using with CSOM) is created from a `PnPContext` we now adhere to the set Azure configuration (graph URL, login URL) [jansenbe - Bert Jansen]
- Adding code to support multiple default values at folder level. #850 [roberAlb - Roberto Ramon]
- MailUtility: fixed memory leak + improved authentication options #853 [koenzomers - Koen Zomers]
- Adding support for vanity domain tenants to SearchExtensions #854 [koenzomers - Koen Zomers]
- Support for different azure environment for team site creation #855 [gautamdsheth - Gautam Sheth]
- Bump Nuget package version dependencies to align with PnP PS needs #856 [gautamdsheth - Gautam Sheth]

## [1.11.0]

### Added

- Added .NET 7 binaries [jansenbe - Bert Jansen]
- Moved to C# 10 [jansenbe - Bert Jansen]
- Adding support to export ListInstance-FieldRef displayName with multilanguages #775 [magarma - Miguel Angel García Martínez]

### Changed

- Fix fileuniqueid and pageuniqueid export #692 [rjbooden - Ronald Booden]
- Added null check for checking if members array is not null #694 [danielpastoor - Daniel Pastoor]
- Add optional parameter to disable welcome message #700 [ohaak2 - Ole Rühaak]
- Calculated field should be created after other fields #627 [friendbool]
- Schema Implementation: ShowPeoplePickerSuggestionsForGuestUsers [pkbullock]
- Schema Implementation: Audience Targeting Classic/Moder [pkbullock]
- Add geo locations that has been recently added #732 [patrikhellgren - Patrik Hellgren]
- Fix ClearDefaultColumnValues working on large lists #717 [cebud - Martin Dubec]
- Export calculated field formula based on title instead of internal name #721 [madsmai - Mads Maibohm]
- Allowing to create PnPContext from ClientContext with existing IPnPContextFactory #762 [heinrich-ulbricht - Heinrich Ulbricht]
- Add support to exporting renamed Title columns to a PnP template #776 [jackpoz - Giacomo Pozzoni]
- Drop unused Microsoft.Extensions.Logging.Abstractions reference [jansenbe - Bert Jansen]
- Check owners if null before calling AddUnifiedGroupMembers #769 [magarma - Miguel Angel García Martínez]
- Fixes for the EnableModernAudienceTargeting method #773 [patrikhellgren - Patrik Hellgren]
- Fix for creating private channels #778 [patrikhellgren - Patrik Hellgren]
- Fix for infinite loop in Replacing Tokens when property values contain the Regex special char "$" #777 [Autophanous]
- Fix LocalizationToken.GetReplaceValue: fallback to old logic #785 [czullu - Christian Zuellig]
- Fix: Failed to resolve termsetid token #786 [czullu - Christian Zuellig]
- Token Regex for fileuniqueid* matches too broadly #751 #763 [heinrich-ulbricht - Heinrich Ulbricht]

## [1.10.0]

### Added

- Added async counterparts for PnP SDK interop. #639 [s-KaiNet - Sergei Sergeev]
- Added GetSitePropertiesById functionality to TenantExtensions #638 [koenzomers - Koen Zomers]

### Changed

- Exporting/Provisioning _ModerationStatus for folders #654 [magarma - Miguel Angel García Martínez]
- Do not try to tokenize non Guid termsetids as they already are tokenized #659 [czullu - Christian Zuellig]
- Adding token parsing of folder name before setting default field values #664 [eduardpaul - Eduard Paul]
- Add ConfigureAwait(false) to AuthenticationManager #665 [RiccardoGDev]
- Fix for using passed PnPMonitoredScope in async method #666 [patrikhellgren - Patrik Hellgren]
- Change to not re-throw caught exception during provisioning #668 [patrikhellgren - Patrik Hellgren]
- Extend timeouts and add retries to teams provisioning #669 [patrikhellgren - Patrik Hellgren]
- Implement show / hide of site title in header using SetChromeOptions #670 [eduardpaul - Eduard Paul]
- Improve folder creation in EnsureFolderPath method #673 [gautamdsheth - Gautam Sheth]
- Add UserAgent to CSOM based access token retrieval in GetAccessToken #642 [andregouveia8 - André Gouveia]
- Remove AddContentTypeHiddenFieldsToList #679 [magarma - Miguel Angel García Martínez]
- Add owners as members too when creating group connected team site using application permissions #680 [gautamdsheth - Gautam Sheth]
- Fix for empty PnP:Templates in the xml #677 [danielpastoor - Daniel Pastoor]
- Fix for getting the teams photo when using application permissions #678 [danielpastoor - Daniel Pastoor]
- Ensure correct PnPContext is returned from the passed ClientContext #676 [danielpastoor - Daniel Pastoor]
- Fix #1696 - issue with team creation , use graph token if possible #681 [gautamdsheth - Gautam Sheth]
- Avoid retrying when the hostname cannot be found #686 [koenzomers - Koen Zomers]

## [1.9.0]

### Added

- Support export folder default values #583 [magarma - Miguel Angel García Martínez]
- Added RequestTemporaryAccessPass method to UsersUtility #605 [koenzomers - Koen Zomers]
- Transformation: added specific page layout transformation #614 [robi26 - Stephan Steiger]

### Changed

- Feature : remove special chars from the SiteAlias #558 [gautamdsheth - Gautam Sheth]
- Fix: set ContextSettings Type to ClientContextType.PnPCoreSdk #566 [czullu - Christian Zuellig]
- Fix: for adding folders in large list #559 [gautamdsheth - Gautam Sheth]
- Added localization support for child nodes in footer #560 [b00johst - John Frankolin]
- Additional changes for fix #498, improving header provisioning scenario #562 [fzbm - Florian Zink]
- Catching File.NotFound exception to prevent error during export #573 [magarma - Miguel Angel García Martínez]
- Check for null before foreach to avoid nullExceptionIssue #574 [magarma - Miguel Angel García Martínez]
- Fix Clear-PnPDefaultColumnValues not working with taxonomy fields #576 [jackpoz - Giacomo Pozzoni]
- Files tab teams first load after creation #588 [roberAlb - Roberto Ramon]
- Adding beta option to MS Graph Users functions #586 [koenzomers - Koen Zomers]
- Added ignoreDefaultProperties to UsersUtility #590 [koenzomers - Koen Zomers]
- Rewrite of the get user delta #602 [koenzomers - Koen Zomers]
- Fix ProcessDataRow ignore html fields as empty even they are not #604 [czullu - Christian Zuellig]
- Fix caching issues with retrieving taxonomy fields on modernization caching #603 [erosu-hab - Elena Rosu]
- Retrieve the target list by url for handler ObjectListInstanceDataRows #607 [BollietMZK]
- Fix exception thrown when a Taxonomy Term owner was not found #628 [jackpoz - Giacomo Pozzoni]

## [1.8.0]

### Added

- Added Sensitivity Labels to Unified Group Creation #536 [NikoMix - Niko]
- Added support to provisioning site collections using the classic site collection creation APIs from within a tenant template [jansenbe - Bert Jansen]

### Changed

- Fixing GetGroupMembers and GetGroupOwners #490 [koenzomers - Koen Zomers]
- Fix for false positive exception logging in GetPrincipalUniqueRoleAssignments #495 [patrikhellgren - Patrik Hellgren]
- Fix for missing token for newly created list content type #496 [patrikhellgren - Patrik Hellgren]
- Fix for issue #500, unable to ensure folder with path characters #501 [jimmywim - Jim Love]
- Use redirectUrl if specified #503 [wobba - Mikael Svenson]
- Support default column lookup #504 [wobba - Mikael Svenson]
- Fix for issue with empty description in UserCustomActions #505 [czullu - Christian Zuellig]
- Fix UrlEncode/Decode Issues with special char #506 [czullu - Christian Zuellig]
- Fix for IsFeatureActiveInternal when Feature does not exist for the Template #507 [czullu - Christian Zuellig]
- Add TEAMCHANNEL#1 to BaseTemplates #508 [czullu - Christian Zuellig]
- Implemented token parsing of team channel name and description #510 [patrikhellgren - Patrik Hellgren]
- Adding top instruction for ListUsers to avoid throttling #513 [koenzomers - Koen Zomers]
- CreateFolderInList Handle Error "To update this folder, go to the channel in Microsoft Teams" #470 [czullu - Christian Zuellig]
- Switched to using version 1.9 of image webpart, needed to ensure images are correctly sized on target pages [jansenbe - Bert Jansen]
- Retry on SocketExcetion in SendAsync #528 [patrikhellgren - Patrik Hellgren]
- Fixing issue when trying to export datarow for list instances #531 [magarma - Miguel Angel García Martínez]
- Fix issues exporting channels and tabs with TeamsAppId and Description #532 [magarma - Miguel Angel García Martínez]
- Changed the property we get when exporting Teams apps #533 [magarma - Miguel Angel García Martínez]
- Fix for Null Exception when trying to set a term value in a file, listItem, and the term label contains a comma #541 [magarma - Miguel Angel García Martínez]
- Missing HeaderLayoutType implemented #498 [jansenbe - Bert Jansen]
- Fix equality comparisons in Provisioning model objects #410 [orty - Serge ARADJ]
- When provisioning pages allow creation of web parts which are not returned as possible web part to add [jansenbe - Bert Jansen]
- Fix #547 - issue with trace log #548 [gautamdsheth - Gautam Sheth]
- Fix issue when folderpath doesn't start by '/' #542 [magarma - Miguel Angel García Martínez]
- Added missing field Type "Geolocation" case in UpdateListItem() #546 [PedroMordeP - Pedro Monte]
- Setting Teams channel as private according to membershipType #549 [magarma - Miguel Angel García Martínez]
- Fix for Culture is not supported exception #554 [patrikhellgren - Patrik Hellgren]
- Added progress logging for provisioning of extensibility handlers #555 [patrikhellgren - Patrik Hellgren]
- Fix for unauthorized exception in EnsureFolder #556 [patrikhellgren - Patrik Hellgren]

## [1.7.0]

### Added


### Changed

- Adding operating system in order to fix issue #737 #440 [koenzomers - Koen Zomers]
- Fixed issue preventing term store data being cached during page transformation [jansenbe - Bert Jansen]
- Updates done to make PnP Framework work without having a dependency on the PnP Core SDK internals [jansenbe - Bert Jansen]
- Updated build-debug script and project file that enables building and testing PnP Framework with a locally build PnP Core SDK assembly [jansenbe - Bert Jansen]
- GetWebSearchCenterUrl makes us loose the pending changes in CSOM Context #454 [czullu - Christian Zuellig]
- Update base templates for the provisioning engine [jansenbe - Bert Jansen]
- Including the requested SelectProperties in the output of ListUsers #460 [koenzomers - Koen Zomers]
- Fix PnPPS #1024 - issue with folder name having special chars #461 [gautamdsheth - Gautam Sheth]
- Fix regression - adding users/groups as site collection admins #462 [gautamdsheth - Gautam Sheth]
- PnP Framework assembly is now strong named #458 #468 [jansenbe - Bert Jansen]
- Fixing issue with SetDefaultColumnValuesImplementation not working for folders with special characters in them #471 [koenzomers - Koen Zomers]
- Feature - additional changes for files/folders with special chars #476 [gautamdsheth - Gautam Sheth]
- Fix: Added additional check to avoid exception when footer not enabled on a site #479 [koenzomers - Koen Zomers]
- Fix: UsersUtility selectProperties bugfix #480 [koenzomers - Koen Zomers]

## [1.6.0]

### Added

- Add support to ClearExistingItems attribute of <pnp:Members> for custom groups #386 [jackpoz - Giacomo Pozzoni]
- Added configuration settings for SharePoint tab entity inside Teams #385 [roberAlb]
- Added new provisioning token for using sequence site tokens in global template context #384 [patrikhellgren - Patrik Hellgren]

### Changed

- Fix TokenParser always returns original associated-group-names #422 [czullu - Christian Zuellig]
- Better fix for issue 390. Now it waits 5 secs between each retry. #418 [luismanez - Luis Manez]
- Fix pnpcontext cache did not work for multitenant #417 [czullu - Christian Zuellig]
- Fix for issue setting ClientSidePage taxonomy field values from parameters empty #407 [magarma - Miguel Angel García Martínez]
- ProcessFields was using wrong Token-Parser #403 [czullu - Christian Zuellig]
- Issue 390 fixed in CreateOrUpdateTeamFromGroupInternal. #391 [luismanez - Luis Manez]
- Fix for content type UpdateChildren not being used #387 [patrikhellgren - Patrik Hellgren]
- Fix so that teams apps are added before channels #382 [patrikhellgren - Patrik Hellgren]
- Added JsonConvertor decorator to UpdateBehavior #380 [thechriskent - Chris Kent]
- Fix pnpcoresdk instance GetClientContext init ContextSettings #370 [czullu - Christian Zuellig]

## [1.5.0]

### Added

- Support for creating a CSOM ClientContext from a PnP Core SDK context [jansenbe - Bert Jansen]
- Minimal support for TEAMCHANNEL Template #268 [czullu - Christian Zuellig]
- PnPSDK Mocking + few more cases isolated #262 [mgwojciech - Marcin Wojciechowski]
- Added implementation of SPWebRequestExecutor that utilizes HttpClient #261 [patrikhellgren - Patrik Hellgren]

### Changed

- Upgrade Microsoft.Identity.Client.Extensions.Msal, Microsoft.Graph, Microsoft.Identity.Client and System.IdentityModel.Tokens.Jwt references #367 [gautamdsheth - Gautam Sheth]
- Fix Access Denied error when processing <pnp:SiteSettings> object #360 [jackpoz - Giacomo Pozzoni]
- Fix: Restore List.EnableFolderCreation value after creating folders #358 [jackpoz - Giacomo Pozzoni]
- Fix: Only specify LCID when needed during team site creation #354 [gautamdsheth - Gautam Sheth]
- Fix for handling folder default values that are empty in provisioning template #346 [patrikhellgren - Patrik Hellgren]
- Fix for valid characters and lower case in site alias #345. Improves #326. [patrikhellgren - Patrik Hellgren]
- Added HostUrl token for Hubsite url property (fixes #338) #343 [gautamdsheth - Gautam Sheth]
- Fix for issue with provisioning default values for root folder #342 [patrikhellgren - Patrik Hellgren]
- Fix #275 - for tenantId missing issue #328/#350 [gautamdsheth - Gautam Sheth]
- Improve alias naming for modern sites. #326 [gautamdsheth - Gautam Sheth]
- LCID validation while creating site collections #325 [gautamdsheth - Gautam Sheth]
- Enhance pnpcoresdk - preseve PnPContext when init with GetClientContext for GetContext #321 [czullu - Christian Zuellig]
- Fixed a bug that updateChildren value was ignored in AddContentTypeToList #318 [antonsmislevics - Antons Mislevics]
- Fix for token parsing content type names in console and logs #316 [patrikhellgren - Patrik Hellgren]
- Fix an issue with possible access of null serverobject in FieldUtilities.FixLookupField #310 [NickSevens - Nick Sevens]
- Fixes tokenization of SharePoint Syntex models when being exported [jansenbe - Bert Jansen]
- Fixed DeviceLogin in AuthenticationManager for single tenant scenario #308 [PaoloPia - Paolo Pialorsi]
- Improved handling of socket exceptions in the ExecuteQueryRetryImplementation #301 [czullu - Christian Zuellig]
- Match JsonPropertyName values in ExtractConfiguration with https://aka.ms/sppnp-extract-configuration-schema #300 [jackpoz - Giacomo Pozzoni]
- Fix tokenize url in new document template #299 [czullu - Christian Zuellig]
- Fix list id token issue when title null #298 [czullu - Christian Zuellig]
- Fix conversion between PnPCore enum values and PnP.Framework enums #297 [jackpoz - Giacomo Pozzoni]
- Fix IEnumerable.Union() result being discarded in ContentByQuerySearchTransformator #296 [jackpoz - Giacomo Pozzoni]
- Improve exception messages when acsTokenGenerator is null in AuthenticationManager #295 [jackpoz - Giacomo Pozzoni]
- Fix hanging request and big list issue with CreateDocumentSet #290 [YannickRe - Yannick Reekmans]
- Fix #271: Added PDL support for creating sites via PnP PowerShell #278 [gautamdsheth - Gautam Sheth]
- Fix issue if SP Group has description with more then 512 char #270 [czullu - Christian Zuellig]
- Fix: Always create private channels with isFavoriteByDefault false #260 [patrikhellgren - Patrik Hellgren]
- Fix: Implemented retry logic for getting and creating teams tabs #259 [patrikhellgren - Patrik Hellgren]
- Fix to add groups as owners of site collections #258 [gautamdsheth - Gautam Sheth]
- Fix url token root site #256 [czullu - Christian Zuellig]

## [1.4.0]

### Added

- Added REST mocking scenario + isolation for two test suites #221 [mgwojciech - Marcin Wojciechowski]
- Added Get/Add EventReceiver method to SiteExtensions #166 [bhishma - Bhishma Bhandari]

### Changed

- Fix to always copy WebRequestExecutorFactory when cloning #255 [patrikhellgren - Patrik Hellgren]
- Align search navigation node deletion with other structural navigation node deletion [jansenbe - Bert Jansen]
- Added NeutralResourcesLanguage assembly attribute [jansenbe - Bert Jansen]
- Deserialze of Template XML does not load ClientSideComponentId on List-UserCustomAction #230 [czullu - Christian Zuellig]
- Fix Site Design creation/update via provisioning engine - WebTemplate not being set #229 [michael-jensen Mike Jensen]
- Fix AudienceUriValidationFailedException exceptions when using AppCatalogScope.Tenant #228 [jackpoz - Giacomo Pozzoni]
- Allow to specify the Sensitivity Label Id when creating a new site collection #226 [jackpoz - Giacomo Pozzoni]
- Fix for ListItem.GetFieldValueAs not working for other types than string #223 [patrikhellgren - Patrik Hellgren]
- Documentation updates #215 [LeonArmston - Leon Armston]

## [1.3.0]

### Added

### Changed

- Adding functionality to deal with all types of Azure Active Directory groups #175 [koenzomers - Koen Zomers]
- Adding VS Code build profile #176 [koenzomers - Koen Zomers]
- Explicitely set UseCookies to false when creating a HttpClient since .NET Framework requires this (versus .NET Core/.NET 5 that work without this setting) [jansenbe - Bert Jansen]
- Only assume missing levels in content type hiarchy when the list was created from an OOB list template [jansenbe - Bert Jansen]
- Enable applying of a theme at web level [jansenbe - Bert Jansen]
- Fix: Changed the way we check the teams tab app id #189 [patrikhellgren - Patrik Hellgren]
- Fix for updating team if a tab had Remove = True #190 [patrikhellgren - Patrik Hellgren]
- Allow to have Custom UserAgent when use PnPHttpClient.Instance.GetHttpClient #195 [czullu - Christian Zuellig]
- Hidden webparts can now be skipped during transformation #194 [jansenbe - Bert Jansen]
- Improved Tenant Id fetch method #198 [gautamdsheth - Gautam Sheth]
- Fix if file is template in /libname/Forms folder and therefore has no ListItemId #206 [czullu - Christian Zuellig]
- Allow for setting the http client timeout via SharePointPnPHttpTimeout as environment variable or app setting [jansenbe - Bert Jansen]

## [1.2.0]

### Added

- Added CreateWith* methods to AuthenticationManager to help creation of new AuthenticationManager objects
- Refactored AuthenticationManager to use the library wide single instance of the HttpClient.
- Support for using the ICustomWebUi to enable interactive auth in PnP PowerShell [erwinvanhunen - Erwin van Hunen]
- Support for offline CSOM testing! #100 [mgwojciech - Marcin Wojciechowski]
- Support for on-premises context creation and cloning, internal only as it's needed to support page transformation from on-prem [jansenbe - Bert Jansen]
- Allow use of tokens for TopicHeader and AlternativeText in Pages #137 [magarma - Miguel Angel Garc�a Mart�nez]

### Changed

- Fixed page transformation caching manager to handle dictionary serialization with non string value as keys. Fixes #110 [jansenbe - Bert Jansen]
- Fix http exception unwrapping, refactor http retry mechanism #107 [sebastianmattar - Sebastian Mattar]
- Fixed page transformation caching manager to handle another dictionary serialization with non string value as keys issue. Fixes #136 [jansenbe - Bert Jansen] 
- Refactor ACS token creation #119 [sebastianmattar - Sebastian Mattar]
- Fix wrong ReadOnly setting on ContentType LinkedFields #128 [czullu - Christian Zuellig]
- Fix for #117: failed to set content type on client side page #135 [czullu - Christian Zuellig]
- Fix bug when trying to add existing member or owner to a unified group. #139 [magarma - Miguel Angel Garc�a Mart�nez]
- Fix: Updating WebTemplateExtensionId value in payload dictionary. #143 [magarma - Miguel Angel Garc�a Mart�nez]
- Fix some warnings #147 [jackpoz - Giacomo Pozzoni]
- Fix Escaped whiteSpace break JSON in NewDocumentTemplates #152 [czullu - Christian Zuellig]
- Fix because Modern List Creation creates CTType with 0x0100ParentOne00Id but ParentOne does not exist #153 [czullu - Christian Zuellig]
- Updated UsersUtility to retrieve all users when requested #157 [koenzomers - Koen Zomers]
- Replace Thread.Sleep() with Task.Delay() in async methods #165 [jackpoz - Giacomo Pozzoni]
- Added additional Graph User properties #160 [koenzomers - Koen Zomers]

## [1.1.0]

### Added

### Changed

- New release due to change in PnP Core SDK that should get included

## [1.0.0]

### Added

- Added Azure OnBehalfOf token acquiring #17 [titns - TTs]
- Added support to extract all teams #27 [gautamdsheth - Gautam Sheth]
- Added SiteAlias to Site Collection creation #29 [patrikhellgren - Patrik Hellgren]
- Added support to document a provisioning template in MD format #39 [kevmcdonk - Kevin McDonnell]

### Changed

- When creating Team through a tenant template using a delegate token the owner of the group that is being created will be set ot the user identified by the token. If an app-only token is provided and no owners are specified in the template and exception will be thrown. [erwinvanhunen - Erwin van Hunen]
- Fix for issue where FooterLink in a sitetemplate get provisioned in reverse order [erwinvanhunen - Erwin van Hunen]
- Removed obsolete Responsive UI methods [erwinvanhunen - Erwin van Hunen]
- Fix for instantiation of extensibility handlers #5 [patrikhellgren - Patrik Hellgren]
- Fix for token parsing when provisioning folders #6 [patrikhellgren - Patrik Hellgren]
- Fix some warnings related to XML comments #9 [jackpoz - Giacomo Pozzoni]
- Fix some warnings #10 [jackpoz - Giacomo Pozzoni]
- fix url encoding issue when writing href values to client_LocationBasedDefaults.html as part of SetDefaultColumnValuesImplementation() #11 [Jaap Vossers - jvossers]
- Fix issue with handling of terms with comma and provided GUID #14 [reusto]
- Ported https://github.com/pnp/PnP-Sites-Core/pull/2797 [jansenbe - Bert Jansen]
- Ported https://github.com/pnp/PnP-Sites-Core/pull/2759 [jansenbe - Bert Jansen]
- Ported https://github.com/pnp/PnP-Sites-Core/pull/2763 [jansenbe - Bert Jansen]
- Ported https://github.com/pnp/PnP-Sites-Core/pull/2746 [jansenbe - Bert Jansen]
- Ported https://github.com/pnp/PnP-Sites-Core/pull/2790 [gautamdsheth - Gautam Sheth]
- Ported https://github.com/pnp/PnP-Sites-Core/pull/2784 [gautamdsheth - Gautam Sheth]
- Ported https://github.com/pnp/PnP-Sites-Core/pull/2775 [gautamdsheth - Gautam Sheth]
- Ported https://github.com/pnp/PnP-Sites-Core/pull/2762 [gautamdsheth - Gautam Sheth]
- Ported https://github.com/pnp/PnP-Sites-Core/pull/2760 [gautamdsheth - Gautam Sheth]
- Add some missing XML comments #20 [jackpoz - Giacomo Pozzoni]
- Ported https://github.com/pnp/PnP-Sites-Core/pull/2802 [jansenbe - Bert Jansen]
- Ported https://github.com/pnp/PnP-Sites-Core/pull/2801 [jansenbe - Bert Jansen]
- Ported https://github.com/pnp/PnP-Sites-Core/pull/2803 [jansenbe - Bert Jansen]
- Fixed NullReferenceException when adding Webhook Subscription #24 [martinewald]
- Replaced graph beta call with already existing private method with v1 graph call #28 [patrikhellgren - Patrik Hellgren]
- Enabled metadata copy of taxonomy and user fields during in-place page modernization [jansenbe - Bert Jansen]
- Fix - Honour Overwrite attribute on Package in Tenant template #33 [YannickRe - Yannick Reekmans]
- Feature - replaced GetFileByServerRelativeUrl to GetFileByServerRelativePath method #31 [gautamdsheth - Gautam Sheth]
- Improvements - removed some extra checks + fix obsolete Telemetry API call #32 [gautamdsheth - Gautam Sheth]
- Ported https://github.com/pnp/PnP-Sites-Core/pull/2583 [jansenbe - Bert Jansen]
- Ported https://github.com/pnp/PnP-Sites-Core/pull/2785 [erwinvanhunen - Erwin van Hunen]
- Ported https://github.com/pnp/PnP-Sites-Core/pull/2756 [erwinvanhunen - Erwin van Hunen]
- Ported https://github.com/pnp/PnP-Sites-Core/pull/2819 [erwinvanhunen - Erwin van Hunen]
- Ported https://github.com/pnp/PnP-Sites-Core/pull/2755 [erwinvanhunen - Erwin van Hunen]
- Ported https://github.com/pnp/PnP-Sites-Core/pull/2745 [erwinvanhunen - Erwin van Hunen]
- Fix ACS token generation #41 [sebastianmattar - Sebastian Mattar]
- Fix some warnings #45 [jackpoz - Giacomo Pozzoni]
- Feature - Additional underlying changes to API #49 [gautamdsheth - Gautam Sheth]
- Fix - sensitivity label + preferred data location missing changes #50 [gautamdsheth - Gautam Sheth]
- Fix for unhandled null reference exception #58 [patrikhellgren - Patrik Hellgren]
- Feature - update beta endpoints to v1.0 for UnifiedGroups methods #62 [gautamdsheth - Gautam Sheth]
- Feature - added additional props for Team Site No Group #63 [gautamdsheth - Gautam Sheth]
- Fix - Parse tokens in the SearchCenterUrl #72 [YannickRe - Yannick Reekmans]
- Cert loading improvements #68 [mbakhoff - M�rt]
- Fix - Keep the existing stack information on rethrowing the exception. #83 [YannickRe - Yannick Reekmans]
- Fix a null reference exception in cases where ClientContextSettings are null. #82 [YannickRe - Yannick Reekmans]
- Fix - app-only issue for teamifying group sites #78 [gautamdsheth - Gautam Sheth]
- Feature - minor improvements related to Graph #77 [gautamdsheth - Gautam Sheth]
- Feature - added support for chunked uploading of files #59 [gautamdsheth - Gautam Sheth]
- Feature - improved best match implementation of content type id #61 [jensotto - Jens Otto Hatlevold]
- Added token parsing of team displayname in log message #96 [patrikhellgren - Patrik Hellgren]
- Added check for existing team before checking archived status #95 [patrikhellgren - Patrik Hellgren]
