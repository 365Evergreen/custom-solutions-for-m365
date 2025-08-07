import * as React from 'react';

export interface IQuickLink {
  title: string;
  url: string;
  icon: string; // e.g., "fa fa-home" or Fluent UI icon class
}

export interface IQuickLinksProps {
  links: IQuickLink[];
  layout: 'compact' | 'grid';
  title?: string;
}

export const QuickLinks: React.FC<IQuickLinksProps> = ({ links, layout, title }) => (
  <div className={`quick-links quick-links--${layout}`}>
    {title && <h2 className="quick-links__title">{title}</h2>}
    <div className="quick-links__container">
      {links.map((link, idx) => (
        <a
          key={idx}
          href={link.url}
          className="quick-link"
          target="_blank"
          rel="noopener noreferrer"
          title={link.title}
        >
          <span className={`quick-link__icon ${link.icon}`} aria-hidden="true"></span>
          <span className="quick-link__text">{link.title}</span>
        </a>
      ))}
    </div>
    <style>{`
      .quick-links--compact .quick-links__container {
        display: flex;
        gap: 12px;
        flex-wrap: wrap;
      }
      .quick-links--grid .quick-links__container {
        display: grid;
        grid-template-columns: repeat(auto-fit, minmax(120px, 1fr));
        gap: 16px;
      }
      .quick-link {
        display: flex;
        align-items: center;
        padding: 8px 12px;
        background: #f3f2f1;
        border-radius: 4px;
        text-decoration: none;
        color: #323130;
        transition: background 0.2s;
      }
      .quick-link:hover {
        background: #e1dfdd;
      }
      .quick-link__icon {
        margin-right: 8px;
        font-size: 1.2em;
      }
      .quick-links__title {
        margin-bottom: 8px;
        font-size: 1.1em;
        font-weight: 600;
      }
    `}</style>
  </div>
);