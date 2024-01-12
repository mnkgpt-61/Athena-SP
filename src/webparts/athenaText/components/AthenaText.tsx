import * as React from 'react';
import styles from './AthenaText.module.scss';
import { IAthenaTextProps } from './IAthenaTextProps';
import { escape } from '@microsoft/sp-lodash-subset';
import * as DOMPurify from 'dompurify';

export default class AthenaText extends React.Component<IAthenaTextProps, {}> {
  public render(): React.ReactElement<IAthenaTextProps> {
    let lines = escape(this.props.displayedText).split('\n');
    let shownElements = [];
    lines.forEach((line, i) => {
      shownElements.push(<span dangerouslySetInnerHTML={{ __html: DOMPurify.sanitize(line) }} />);
      if (i < (lines.length - 1))
        shownElements.push(<br />);
    });

    const { semanticColors } = this.props.themeVariant;

    return (
      <div className={styles.athenaText} style={{ backgroundColor: semanticColors.bodyBackground, position: this.props.position }}>
        <div className={styles.displayedText + ' ' + (this.props.selectedStyle > 0 ? styles['heading' + this.props.selectedStyle] : '') + ' ' + (this.props.textLayout > 0 ? styles['layout' + this.props.textLayout] : '')}>

          {shownElements}

        </div>
      </div>
    );
  }
}
