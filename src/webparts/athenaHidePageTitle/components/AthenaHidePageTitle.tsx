import * as React from 'react';
import styles from './AthenaHidePageTitle.module.scss';
import { IAthenaHidePageTitleProps } from './IAthenaHidePageTitleProps';
import { escape } from '@microsoft/sp-lodash-subset';

export default class AthenaHidePageTitle extends React.Component<IAthenaHidePageTitleProps, {}> {
  public render(): React.ReactElement<IAthenaHidePageTitleProps> {
    return (
      <div className={ styles.athenaHidePageTitle }>
        <div className={ styles.container }>
          <div className={ styles.row }>
            <div className={ styles.column }>
              <span className={ styles.label }>Web part for the page title hiding. Open Configuration panel.</span>
            </div>
          </div>
        </div>
      </div>
    );
  }
}
