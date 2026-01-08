// PnP and React
import { Placeholder } from "@pnp/spfx-controls-react/lib/Placeholder";
import * as React from 'react';

// Athena Imports
import PBIAppNavControlButtons from './PBIAppNavControlButtons';
import { IFilterSelected } from '../../../models/IFilterSelected';
import { IPBIAppNavControlOptions } from '../../../models/IPBIAppNavControlOptions';
import { INavigationDataReturn } from '../../../models/INavigationDataReturn';
import { Constants } from '../../../framework/Constants';
import * as strings from 'AthenaListRollupFilterWebPartStrings';
import styles from './PBIAppNav.module.scss';
import { IDropdownOption } from "@fluentui/react/lib/components/Dropdown";

export interface IPBIAppNavProps {
  navigationItems: any[];
  navigationItemsConfig: any;
  onEventSelected: (event: any) => void;
  doConfigure: boolean;
  onConfigure: () => void;
  orientationOfNavigation:boolean
}

export interface IPBIAppNavState {
  navigationItemsSelected: IFilterSelected[];
  navigationItemControls: IPBIAppNavControlOptions[];
  orientationOfNavigation:boolean
}

export default class PBIAppNav extends React.Component<IPBIAppNavProps, IPBIAppNavState> {
  constructor(props, state) {
    super(props);
    this.state = { navigationItemsSelected: [], navigationItemControls: [],orientationOfNavigation:this.props.orientationOfNavigation };
  }

  public componentDidMount(): void {
    try {
      let regex = new RegExp(/^[ 0-9a-zA-Z!@#%'*$^&._/-]*$/);
      let navigationItemControls: IPBIAppNavControlOptions[] = [];
      if (this.props.navigationItems && this.props.navigationItems.length > 0) {
        this.props.navigationItems.forEach((button) => {
          navigationItemControls.push({
            key: button.uniqueId, title: regex.exec(button.NavigationTitle)[0], controlTooltip: button.ButtonDescription,
            text: regex.exec(button.NavigationTitle)[0]
          });
        });
      }
      this.setState({ navigationItemsSelected: [], navigationItemControls: navigationItemControls });
    }
    catch (err) {
      this.state = { navigationItemsSelected: [], navigationItemControls: [],orientationOfNavigation:this.props.orientationOfNavigation };
      throw err;
    }
  }

  public render(): React.ReactElement<IPBIAppNavProps> {
    return (
      <div className={styles.ListRollupFilter}>
        {(this.props.doConfigure && window.location.search.indexOf(Constants.editMode) >= 0) &&
          <Placeholder
            iconName='Edit'
            iconText={strings.PlaceholderIconText}
            description={strings.PlaceholderDescription}
            buttonLabel={strings.PlaceholderButton}
            onConfigure={this.props.onConfigure} />}
        {!this.props.doConfigure &&
          <div className={styles.container}>
            <div className={styles.row}>
              {<PBIAppNavControlButtons elements={this.state.navigationItemControls} orientationOfNavigation={this.state.orientationOfNavigation}  onChange={this.onButtonClicked} ></PBIAppNavControlButtons>}
            </div>
          </div>
        }
      </div>
    );
  }

  public onButtonClicked = ((e: React.FormEvent<HTMLDivElement>, item: IDropdownOption, id: string) => {
    if (item && e.type === "click") {
      var selections: IFilterSelected[] = [];
      selections.push({ id: id, items: [item] });
      this.setState({ navigationItemsSelected: selections });
      var returnProperty: INavigationDataReturn = {
        GroupId: "",
        ReportId: "",
        SharedReportId: "",
        DashboardId: "",
        Height: null,
        Width: null,
        TileId: "",
        ReportPage: "",
        ReportVisualName: "",
        ReportType: ""
      };

      var btnList = this.props.navigationItems.filter((items: any) => { return items.uniqueId === item.key; });
      var btnConfigList = this.props.navigationItemsConfig.filter((items: any) => { return items.NavigationParent === item.key; });
      if (btnList !== undefined && btnConfigList !== undefined && btnList.length > 0 && btnConfigList.length > 0) {
        returnProperty.GroupId = btnConfigList[0].groupId;
        returnProperty.ReportId = btnConfigList[0].reportId;
        returnProperty.SharedReportId = btnConfigList[0].sharedReportId;
        returnProperty.DashboardId = btnConfigList[0].dashboardId;
        returnProperty.Height = btnConfigList[0].height as number;
        returnProperty.Width = btnConfigList[0].width as number;
        returnProperty.TileId = btnConfigList[0].tileId;
        returnProperty.ReportPage = btnConfigList[0].reportPage;
        returnProperty.ReportVisualName = btnConfigList[0].visualName;
        returnProperty.ReportType = btnList[0].ReportType;
      }
      this.props.onEventSelected(returnProperty);
    }
  });
}
