import * as React from 'react';
import styles from './AthenaGoals.module.scss';
import { IAthenaGoalsProps } from './IAthenaGoalsProps';
import { escape } from '@microsoft/sp-lodash-subset';

import { PowerBiService } from '../../../services/PowerBiService';
import { DocumentCard, DocumentCardDetails,DocumentCardActivity, DocumentCardLocation, DocumentCardTitle, PrimaryButton, DocumentCardType } from 'office-ui-fabric-react';
import { ServiceScope } from '@microsoft/sp-core-library';
import { FontSizes } from 'office-ui-fabric-react/lib/Styling';

export interface IAthenaGoalsState {
  name:string;
  duedate:string;
  value:number;
  target:number;
  status:number;
  cardshow:boolean;
  statusValue:string;
  statusColor:string;
}
export default class AthenaGoals extends React.Component<IAthenaGoalsProps, IAthenaGoalsState> {
  constructor(props: IAthenaGoalsProps) {
    super(props);
    this.state = {
      name:"",
      duedate:"",
      value:0,
      target:0,
      status:null,
      cardshow:false,
      statusValue:"",
      statusColor:""
    };
  }
  public componentDidMount() {
    this.getGoalByID();
  }
  public render(): React.ReactElement<IAthenaGoalsProps> {
    const {
      description,
      isDarkTheme,
      environmentMessage,
      hasTeamsContext,
      userDisplayName
    } = this.props;

    
    return (
      
      <section className={`${styles.athenaGoals} ${hasTeamsContext ? styles.teams : ''}`}>
       {this.state.cardshow && (<DocumentCard
             aria-label="dc"
             type={DocumentCardType.normal}
             className={styles.container}
           >
            <div className={styles.goalname}>{this.state.name}</div>
          <div style={{fontSize: "medium",fontStyle: "italic",paddingLeft: "20px"}}>{this.state.value}/{this.state.target}</div>
          <div className={styles.dateandstatus}>
          <div style={{backgroundColor:this.state.statusColor,paddingLeft:"20px",paddingRight:"20px",paddingBottom:"5px",paddingTop:"5px",borderRadius:"20px"}}>{this.state.statusValue}</div>
          <label >Due</label>
          <span style={{marginLeft: "-30px"}}>{this.state.duedate}</span>
          </div>
         
        </DocumentCard>)}
       
      </section>
    );
  }

  public getGoalByID=async () => {
    let goalsOdataResult= await PowerBiService.getGoalByID( this.props.GroupID,this.props.GoalID,this.props.ScorecardID,this.props.context.serviceScope)
   .catch((err) => { throw err; });
   console.log(goalsOdataResult);
   this.setState({cardshow:true, name:goalsOdataResult.name,duedate:new Date(goalsOdataResult.completionDate).toLocaleDateString(),value:goalsOdataResult.goalValues[0].value,target:goalsOdataResult.goalValues[0].target,status:goalsOdataResult.goalValues[0].status});
   switch(this.state.status){
    case 0:this.setState({statusValue:"Not started",statusColor:"lightgrayy"});break;
    case 1:this.setState({statusValue:"On track",statusColor:"lightGreen"});break;
    case 2:this.setState({statusValue:"At risk",statusColor:"red"});break;
    case 3:this.setState({statusValue:"Behind",statusColor:"yellow"});break;
    case 4: this.setState({statusValue:"Overdue",statusColor:"orange"});
    break;
    case 5:this.setState({statusValue:"Completed",statusColor:"Pink"});break;
    default:this.setState({statusValue:"----",statusColor:""});break;
  }
  }
}
