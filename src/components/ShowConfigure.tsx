import * as React from 'react';
import styles from './ShowConfigure.module.scss';
import { IShowConfigureProps } from './IShowConfigureProps';
import { Placeholder } from "@pnp/spfx-controls-react/lib/Placeholder";
import * as strings from 'AthenaListRollupFilterWebPartStrings';


export default class ShowConfigure extends React.Component<IShowConfigureProps, {}> {
  public render(): React.ReactElement<IShowConfigureProps> {
    return (
      <div className={styles.ShowConfigure}>
        <Placeholder
          iconName='Edit'
          iconText={strings.PlaceholderIconText}
          description={strings.PlaceholderDescription}
          buttonLabel={strings.PlaceholderButton}
          onConfigure={this.props.onConfigure} />
      </div>
    );
  }
}