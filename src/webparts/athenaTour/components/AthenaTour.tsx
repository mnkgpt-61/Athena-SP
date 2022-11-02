import * as React from 'react';
import styles from './AthenaTour.module.scss';
import { IAthenaTourProps } from './IAthenaTourProps';
import { escape } from '@microsoft/sp-lodash-subset';
import { PrimaryButton } from 'office-ui-fabric-react';
import Tour from 'reactour';
import { disableBodyScroll, enableBodyScroll } from "body-scroll-lock";
import { Placeholder } from "@pnp/spfx-controls-react/lib/Placeholder";
import * as strings from 'AthenaTourWebPartStrings';
import DOMPurify from 'dompurify';


export interface IAthenaTourState {
  isTourOpen: boolean;
  steps: any[];
  tourDisabled: boolean;
}
export default class AthenaTour extends React.Component<IAthenaTourProps, IAthenaTourState> {

  constructor(props: IAthenaTourProps) {
    super(props);
    this.state = {
      isTourOpen: false,
      steps: [],
      tourDisabled: true
    };
  }
  public componentDidMount() {
    this.setState({ steps: this.getTourSteps(this.props.tourStepsData) });
    if (this.props.tourStepsData != undefined && this.props.tourStepsData.length > 0) {
      this.setState({ tourDisabled: false });
    }
  }
  public componentDidUpdate(newProps) {
    if (JSON.stringify(this.props.tourStepsData) != JSON.stringify(newProps.tourStepsData)) {
      this.setState({ steps: this.getTourSteps(this.props.tourStepsData) });
      if (this.props.tourStepsData != undefined && this.props.tourStepsData.length > 0) {
        this.setState({ tourDisabled: false });
      } else {
        this.setState({ tourDisabled: true });
      }
    }
  }
  public render(): React.ReactElement<IAthenaTourProps> {

    if (( window.location.search.indexOf("Mode=Edit") >= 0)&&( this.props.tourStepsData == undefined  || (this.props.tourButtonText == null && this.props.webpartUI==false))){
      return <Placeholder
        iconName='Edit'
        iconText={strings.placeholderIconText}
        description={strings.placeholderDescription}
        buttonLabel={strings.placeholderButton}
        onConfigure={this._onConfigure} />;
    }
    else {
      return (
        <>
          <div className={styles.athenaTour}>
            {((this.props.tourButtonText != null) && !this.state.tourDisabled && !this.props.webpartUI) &&
              <PrimaryButton
                primary text={this.props.tourButtonText}
                disabled={this.state.tourDisabled}
                onClick={this._openTour}
                checked={this.state.isTourOpen}
                className={styles.tourButton}
              >
              </PrimaryButton>

            }
            {(!this.state.tourDisabled && (this.props.imgUrl != null) && this.props.webpartUI) &&
              <a>
                <img style={{ float: "right" }} src={this.props.imgUrl} onClick={this._openTour} width={this.props.pictureWidth} height={this.props.pictureHeight} ></img>
              </a>

            }
            <Tour
              onRequestClose={this._closeTour}
              startAt={0}
              steps={this.state.steps}
              isOpen={this.state.isTourOpen}
              maskClassName="mask"
              className={styles.TourCustomCss}
              accentColor={"#FBB0B8"}
              rounded={10}
              onAfterOpen={this._disableBody}
              onBeforeClose={this._enableBody}
              showNumber={false}
              closeWithMask={false}
              lastStepNextButton={<PrimaryButton>End tour</PrimaryButton>}
            />

          </div>
        </>
      );
    }
  }
  private _onConfigure = () => {
    this.props.context.propertyPane.open();
  }
  private _openTour = () => {
    this.setState({ isTourOpen: true });
  }
  private _disableBody = target => {
    disableBodyScroll(target);

  }
  private _enableBody = target => {
    enableBodyScroll(target);
  }

  private _closeTour = () => {
    this.setState({ isTourOpen: false });
  }

  public getTourSteps(settings: any[]): any[] {
    var result: any[] = new Array<any>();

    if (settings != undefined) {
      settings.sort((a, b) => (a.position < b.position) ? -1 : 1);

      settings.forEach(ele => {
        let lines = escape(ele.stepDescription).split('\n');
        let shownDescription = [];
        lines.forEach((line, i) => {
          shownDescription.push(<span dangerouslySetInnerHTML={{ __html: DOMPurify.sanitize(line) }} />);
          if (i < (lines.length - 1))
            shownDescription.push(<br />);
        });

        if (ele.enabled) {
          result.push(
            {
              selector: '[data-sp-feature-instance-id=\'' + ele.webPart + '\']',
              content: shownDescription
            });
        }
      });

    }

    return result;
  }
}
