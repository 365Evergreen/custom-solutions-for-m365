export interface IRecruitmentLink {
  title: string;
  url: string;
  icon: string;
}

export interface IRecruitmentLinksProps {
  title: string;
  layout: 'compact' | 'grid';
  links: IRecruitmentLink[];
  isDarkTheme: boolean;
  environmentMessage: string;
  hasTeamsContext: boolean;
  userDisplayName: string;
}

