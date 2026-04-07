Office.onReady();

function onMessageSendHandler(event) {
    Office.context.mailbox.item.attachments.getAsync(function (result) {
        if (result.status === Office.AsyncResultStatus.Succeeded) {
            var attachments = result.value;

            if (attachments.length > 0) {
                // Attachment detected — block send and show warning
                event.completed({
                    allowEvent: false,
                    cancelLabel: "Go Back",
                    errorMessage: "There is an attachment added to your email. Please check the recipients are correct and authorised to see its contents."
                });
            } else {
                // No attachments — allow send normally
                event.completed({ allowEvent: true });
            }
        } else {
            // If we can't check, allow send to avoid blocking users
            event.completed({ allowEvent: true });
        }
    });
}

// Register the handler
Office.actions.associate("onMessageSendHandler", onMessageSendHandler);