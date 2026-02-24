Office.onReady(() => {});

function addTag(tag) {
    Office.context.mailbox.item.subject.getAsync(function(result) {
        let subject = result.value || "";

        let prefixMatch = subject.match(/^(RE:|FW:)\s*/i);
        let prefix = prefixMatch ? prefixMatch[0] : "";
        let cleanSubject = subject.replace(/^(RE:|FW:)\s*/i, "");

        if (!/^(ACTION|REVIEW|DECISION|INFORM)/i.test(cleanSubject)) {
            Office.context.mailbox.item.subject.setAsync(
                prefix + tag + ": " + cleanSubject
            );
        }
    });
}

function addAction() { addTag("ACTION"); }
function addReview() { addTag("REVIEW"); }
function addDecision() { addTag("DECISION"); }
function addInform() { addTag("INFORM"); }
