
export interface IRecruitmentLink {
  title: string;
  url: string;
  icon?: string;
}


export interface IRecruitmentLinksProps {
  title: string;
  layout: 'compact' | 'filmstrip' | 'grid' | 'button' | 'list' | 'tiles';
  showImage: boolean;
  animation: boolean;
  showTitle: boolean;
  headingLevel: 'h2' | 'h3' | 'h4';
  links: IRecruitmentLink[];
}

