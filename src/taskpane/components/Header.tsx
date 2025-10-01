import * as React from "react";
import { Image, tokens, makeStyles, Button } from "@fluentui/react-components";
import CellFetcher from "./CellFetcher";

export interface HeaderProps {
  title: string;
  logo: string;
  message: string;
}

const useStyles = makeStyles({
  welcome__header: {
    display: "flex",
    flexDirection: "column",
    alignItems: "center",
    paddingBottom: "30px",
    paddingTop: "100px",
    backgroundColor: tokens.colorNeutralBackground3,
  },
  message: {
    fontSize: tokens.fontSizeHero900,
    fontWeight: tokens.fontWeightRegular,
    fontColor: tokens.colorNeutralBackgroundStatic,
  },
  actionButton: {
    paddingLeft: "16px",
    paddingRight: "16px",
    paddingTop: "10px",
    paddingBottom: "10px",
    marginTop: "8px",
  },
});

export interface HeaderWithNavProps extends HeaderProps {
  onOpenDataEntry?: () => void;
  onOpenCellData?: () => void;
  onOpenApiFetch?: () => void;
}

const Header: React.FC<HeaderWithNavProps> = (props: HeaderWithNavProps) => {
  const { title, logo, message, onOpenDataEntry, onOpenCellData, onOpenApiFetch } = props;
  const styles = useStyles();

  return (
    <section className={styles.welcome__header}>
      <Image width="90" height="90" src={logo} alt={title} />
      <h1 className={styles.message}>{message}</h1>
      {onOpenCellData && (
        <Button className={styles.actionButton} appearance="primary" onClick={onOpenCellData}>
          Fetch Selected Cell Data
        </Button>
      )}
      {onOpenDataEntry && (
        <Button className={styles.actionButton} appearance="primary" onClick={onOpenDataEntry}>
          Manual Data Entry
        </Button>
      )}
      {onOpenApiFetch && (
        <Button className={styles.actionButton} appearance="primary" onClick={onOpenApiFetch}>
          Fetch From API
        </Button>
      )}
    </section>
  );
};

export default Header;
