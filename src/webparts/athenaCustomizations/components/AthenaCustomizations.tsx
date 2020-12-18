import * as React from 'react';
import styles from './AthenaCustomizations.module.scss';
import { IAthenaCustomizationsProps } from './IAthenaCustomizationsProps';
import { escape } from '@microsoft/sp-lodash-subset';

export default class AthenaCustomizations extends React.Component<IAthenaCustomizationsProps, {}> {
  public render(): React.ReactElement<IAthenaCustomizationsProps> {
    return (
      <div className={ styles.athenaCustomizations }>
        <div className={ styles.container }>
          <div className={ styles.row }>
            <div className={ styles.column }>
              <span className={ styles.title }>Hello! Welcome to SharePoint Online!</span>
              <span className={ styles.title }>Test #1 Pipelines check.</span>
              <p className={ styles.subTitle }>Customize SharePoint experiences using Web Parts.</p>
              <p className={ styles.description }>{escape(this.props.description)}</p>
              <a href="https://aka.ms/spfx" className={ styles.button }>
                <span className={ styles.label }>Learn more</span>
              </a>
            </div>
          </div>
        </div>
      </div>
    );
  }
}
