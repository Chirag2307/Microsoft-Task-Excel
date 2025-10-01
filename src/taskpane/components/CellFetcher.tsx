import * as React from "react";
import { Button, makeStyles } from "@fluentui/react-components";

export interface CellFetcherPageProps {
  onBack: () => void;
}

const useStyles = makeStyles({
  container: {
		display: "flex",
		flexDirection: "column",
		alignItems: "center",
		justifyContent: "center",
		minHeight: "100vh",
		gap: "12px",
		padding: "16px",
	},
	actions: {
		display: "flex",
		gap: "8px",
		marginTop: "8px",
	},
	box: {
		maxWidth: "520px",
		width: "100%",
	},
  status: {
		minHeight: "20px",
		maxWidth: "520px",
		textAlign: "center",
	},
});

const CellFetcherPage: React.FC<CellFetcherPageProps> = ({ onBack }: CellFetcherPageProps) => {
  const styles = useStyles();
  const [cellValue, setCellValue] = React.useState<string>("");
  const [cellAddress, setCellAddress] = React.useState<string>("");
  const [status, setStatus] = React.useState<string>("");

  const fetchCellData = async () => {
    setStatus("");
    try {
      // @ts-ignore
      await Excel.run(async (context: any) => {
        const range = context.workbook.getSelectedRange();
        range.load(["address", "values"]);
        await context.sync();
        setCellValue(range.values[0][0]?.toString() ?? "");
        setCellAddress(range.address);
      });
    } catch (error) {
      setStatus("Error fetching cell data. Select a single cell and try again.");
      setCellValue("");
      setCellAddress("");
    }
  };

  return (
    <div className={styles.container}>
      <div className={styles.actions}>
        <Button onClick={onBack}>Back</Button>
        <Button appearance="primary" onClick={fetchCellData}>Fetch Selected Cell Data</Button>
      </div>
      <div className={styles.box}>
        {cellAddress && (
          <>
            <p><strong>Cell Address:</strong> {cellAddress}</p>
            <p><strong>Cell Value:</strong> {cellValue}</p>
          </>
        )}
        {!cellAddress && !status && (
          <p>Select a cell in Excel, then click Fetch Selected Cell Data.</p>
        )}
        {status && <div className={styles.status}>{status}</div>}
      </div>
    </div>
  );
};

export default CellFetcherPage;