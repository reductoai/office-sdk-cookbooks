/** A question that needs a yes before `run`; `danger` paints the action red. */
export type ConfirmRequest = {
  title: string;
  body: string;
  action: string;
  danger?: boolean;
  run: () => void;
};

/** One line of text to ask for, such as a new file name. */
export type TextRequest = {
  title: string;
  label: string;
  value: string;
  action: string;
  run: (value: string) => void;
};
