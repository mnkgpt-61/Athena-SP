import * as React from "react";
import * as strings from "AthenaDataTableWebPartStrings";
import { CSVLink } from "react-csv";
import styles from "./ExportItemsToCSV.module.scss";
import { IIconProps } from "office-ui-fabric-react/lib/Icon";
import { PrimaryButton } from "office-ui-fabric-react/lib/Button";
interface IExportToCSV {
  columnHeader: Array<string>;
  listName: string;
  description: string;
  dataSource: () => any[];
}

export function ExportListItemsToCSV(props: IExportToCSV) {
  const downloadIcon: IIconProps = { iconName: "Download" };

  let { listName, dataSource } = props;

  return (
    <CSVLink data={dataSource()} filename={`${listName}.csv`}>
      <PrimaryButton
        text={strings.DownloadAsCSVLabel}
        iconProps={downloadIcon}
        className={styles.exportToBtnCsv}
      />
    </CSVLink>
  );
}