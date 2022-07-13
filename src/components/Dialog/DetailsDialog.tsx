import * as React from 'react';  
import { Dialog, DialogFooter, DialogType } from 'office-ui-fabric-react/lib/Dialog';  
import { DefaultButton, IButtonStyles, PrimaryButton } from 'office-ui-fabric-react/lib/Button';  
import styles from './DetailsDialog.module.scss';  
  
export interface DetailsDialogProps {  
  children?: never[]  ;
  item: any;  
  open: boolean;  
  onClose: () => void  ;
}  
  
export function DetailsDialog(props: DetailsDialogProps) {  
  
  function formatValue(val: string) {  
    return (val ? val : "-");  
  }  
  
  const { open, onClose, item } = props;  
  
  const dialogStyles = { main: { maxWidth: 800 } };  
  
  
  const dialogContentProps = {  
    type: DialogType.normal,  
    title: 'Item Details',  
  };  
  
  const handleClose = () => () => {  
    onClose();  
  };  
  
  const modalProps = {  
    isBlocking: true,  
  }  ;
  const iconBtnStyles={
    color:'Red',
    marginLeft:'auto',
    marginTop:'4px',
    marginRight:'2px'
  };
  
  return (  
    <div id="detailsDialog">
      
    <Dialog  
      hidden={!open}  
      onDismiss={handleClose()}  
      dialogContentProps={dialogContentProps}  
      styles={dialogStyles}  
      modalProps={modalProps}>  
    <div className={styles.detailsGrid}>
      {
      Object.keys(item).map((key,i)=>
       <>
        <div key={i} style={{margin: '15px 0 0 0'}}>
        <strong>{key}:</strong>
        </div>
        <div>{item[key]}</div>
        </>
      )
       }
    </div>  
     
      
      <DialogFooter>  
        <DefaultButton onClick={handleClose()} text="Cancel" />  
      </DialogFooter>  
      </Dialog>

  

    </div>
  );  
}  