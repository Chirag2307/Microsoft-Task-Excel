import * as React from "react";
import { Button, Input, makeStyles } from "@fluentui/react-components";

export interface DataEntryProps {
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
	input: {
		width: "100%",
		maxWidth: "520px",
	},
	actions: {
		display: "flex",
		gap: "8px",
		marginTop: "8px",
	},
	status: {
		minHeight: "20px",
		maxWidth: "520px",
		textAlign: "center",
	},
});

const DataEntry: React.FC<DataEntryProps> = ({ onBack }: DataEntryProps) => {
  const styles = useStyles();
  const [value, setValue] = React.useState<string>("");
  const [cellAddress, setCellAddress] = React.useState<string>("");
  const [status, setStatus] = React.useState<string>("");
  const [isWriting, setIsWriting] = React.useState<boolean>(false);

  const writeToExcel = async () => {
    if (!cellAddress) {
      setStatus("Enter a cell address, e.g., A1");
      return;
    }
    setIsWriting(true);
    setStatus("");

    try {
      // @ts-ignore
      await Excel.run(async (context: any) => {
        const sheet = context.workbook.worksheets.getActiveWorksheet();
        const range = sheet.getRange(cellAddress);
        range.values = [[value]];
        await context.sync();
      });
      setStatus(`Wrote to ${cellAddress}`);
    } catch (error) {
      setStatus("Failed to write to Excel. Check the cell address.");
    } finally {
      setIsWriting(false);
    }
  };

  return (
    <div className={styles.container}>
      <div className={styles.actions}>
        <Button onClick={onBack}>Back</Button>
      </div>
      <Input
        className={styles.input}
        id="cellValue"
        placeholder="Enter value to write"
        value={value}
        onChange={(e) => setValue((e.target as HTMLInputElement).value)}
      />
      <Input
        className={styles.input}
        id="cellAddress"
        placeholder="A1"
        value={cellAddress}
        onChange={(e) => setCellAddress((e.target as HTMLInputElement).value)}
      />

      <div className={styles.actions}>
        <Button appearance="primary" onClick={writeToExcel} disabled={isWriting}>
          {isWriting ? "Writing..." : "Submit"}
        </Button>
      </div>

      <div className={styles.status}>{status}</div>
    </div>
  );
};

export default DataEntry;



