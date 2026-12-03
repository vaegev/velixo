import { Body1, makeStyles, Title3, tokens } from "@fluentui/react-components";
import { OrientationPicker } from "./OrientationPicker";

const useStyles = makeStyles({
  root: {
    display: "flex",
    flexDirection: "column",
    gap: tokens.spacingVerticalL,
    padding: tokens.spacingHorizontalL,
  },
});

export function App() {
  const styles = useStyles();

  return (
    <main className={styles.root}>
      <Title3 as="h1">Factorial settings</Title3>
      <Body1 as="p">
        Type <code>=TESTVELIXO.FACTORIALROW(5)</code> in a cell to get the factorials 0! to 5!.
      </Body1>
      <OrientationPicker />
    </main>
  );
}
