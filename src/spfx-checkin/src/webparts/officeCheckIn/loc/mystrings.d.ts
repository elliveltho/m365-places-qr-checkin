declare interface IOfficeCheckInWebPartStrings {
  PropertyPaneDescription: string;
  BasicGroupName: string;
  DefaultPlaceIdFieldLabel: string;
  PlacesPortalUrlFieldLabel: string;
  AppLocalEnvironmentSharePoint: string;
  AppLocalEnvironmentTeams: string;
  AppLocalEnvironmentOffice: string;
  AppLocalEnvironmentOutlook: string;
  AppSharePointEnvironment: string;
  AppTeamsTabEnvironment: string;
  AppOfficeEnvironment: string;
  AppOutlookEnvironment: string;
  UnknownEnvironment: string;
}

declare module 'OfficeCheckInWebPartStrings' {
  const strings: IOfficeCheckInWebPartStrings;
  export = strings;
}
