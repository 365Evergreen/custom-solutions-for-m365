import * as React from 'react';
import styles from './RecruitmentLinks.module.scss';
import type { IRecruitmentLinksProps } from './IRecruitmentLinksProps';

export default class RecruitmentLinks extends React.Component<IRecruitmentLinksProps> {
  public render(): React.ReactElement<IRecruitmentLinksProps> {
    const { title, layout, links } = this.props;

    return (
      <section className={styles.recruitmentLinks}>
        {title && <h2 className={styles.title}>{title}</h2>}
        <div className={`${styles.container} ${styles[layout]}`}>
          {links && links.length > 0 ? (
            links.map((link, idx) => (
              <a key={idx} href={link.url} target="_blank" rel="noreferrer" className={styles.link}>
                {link.icon && <span className={`ms-Icon ms-Icon--${link.icon}`} aria-hidden="true" />} 
                <span className={styles.linkText}>{link.title}</span>
              </a>
            ))
          ) : (
            <p>No links configured.</p>
          )}
        </div>
      </section>
    );
  }
}
