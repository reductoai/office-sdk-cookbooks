import {
  AlertDialog,
  AlertDialogBackdrop,
  AlertDialogClose,
  AlertDialogContent,
  AlertDialogDescription,
  AlertDialogTitle,
  createConfirm,
} from "@ui-sdk/react/alert-dialog";

const ask = createConfirm<{ name: string }>();

/** Asks before a file leaves IndexedDB for good. */
export function confirmDelete(name: string): Promise<boolean> {
  return ask({ name });
}

export function ConfirmHost() {
  return (
    <AlertDialog controller={ask.controller}>
      <AlertDialogBackdrop className="backdrop" />
      <AlertDialogContent<{ name: string }> className="dialog">
        {(state) => (
          <>
            <AlertDialogTitle className="dialog-title">
              Delete {state.payload?.name}?
            </AlertDialogTitle>
            <AlertDialogDescription className="dialog-text">
              Files are kept only in this browser, so you cannot get them back.
            </AlertDialogDescription>
            <div className="dialog-actions">
              <AlertDialogClose className="chip">Cancel</AlertDialogClose>
              <AlertDialogClose className="chip danger" value="confirm">
                Delete
              </AlertDialogClose>
            </div>
          </>
        )}
      </AlertDialogContent>
    </AlertDialog>
  );
}
