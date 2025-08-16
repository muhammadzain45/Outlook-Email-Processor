import React, { useState, useEffect } from "react";
import {
  Box,
  Button,
  Card,
  CardContent,
  CircularProgress,
  Divider,
  Stack,
  Typography,
  Avatar,
  IconButton,
  Alert,
  List,
  ListItem,
  Dialog,
  DialogTitle,
  DialogContent,
  DialogActions,
  TextField,
} from "@mui/material";
import SendIcon from "@mui/icons-material/Send";
import CloudDoneIcon from "@mui/icons-material/CloudDone";
import RefreshIcon from "@mui/icons-material/Refresh";
import CheckCircleOutlineIcon from "@mui/icons-material/CheckCircleOutline";
import EmailIcon from "@mui/icons-material/Email";
import CloseIcon from "@mui/icons-material/Close";
import AutorenewIcon from "@mui/icons-material/Autorenew";
import DescriptionIcon from "@mui/icons-material/Description";

declare global {
  interface Window {
    Office?: any;
  }
}

// Data Type Definitions
type EmailMessage = {
  id: string;
  subject: string;
  from?: string;
  to?: string[];
  bodyHtml?: string;
  bodyText?: string;
  dateTime?: string;
};

type ServerResponse = {
  status: string;
  summary: string;
  insights: { id: number; label: string; value: string }[];
  originalPayload: any;
  emailSummary?: string;
  categoryName?: string;
  addressDetails?: string[];
  actionItemsList?: string[];
};

type DraftRequestPayload = {
  email_content: string;
  tone: string;
  purpose: string;
  length: string;
  tenant_id: string;
};

type DraftResponse = {
  subject: string;
  body: string;
  greeting: string;
  closing: string;
};

// Color Palette
const primaryColor = "#005A9E";
const primaryLightColor = "#E6F0FA";
const secondaryColor = "#0078D4";
const successColor = "#2E7D32";
const errorColor = "#D32F2F";

// Default font size
const BASE_FONT_SIZE = 16;
const rem = (px: number) => `${px / BASE_FONT_SIZE}rem`;

export default function OutlookEmailDemo(): JSX.Element {
  const [loadingFetch, setLoadingFetch] = useState(false);
  const [loadingServer, setLoadingServer] = useState(false);
  const [loadingDraft, setLoadingDraft] = useState(false);
  const [emails, setEmails] = useState<EmailMessage[]>([]);
  const [serverResponse, setServerResponse] = useState<ServerResponse | null>(null);
  const [error, setError] = useState<string | null>(null);
  const [isJsonDialogVisible, setIsJsonDialogVisible] = useState(false);
  const [isCompact, setIsCompact] = useState(window.innerWidth < 400);
  const [draftResponse, setDraftResponse] = useState<DraftResponse | null>(null);
  const [draftTone, setDraftTone] = useState("Professional");
  const [draftPurpose, setDraftPurpose] = useState("Acknowledge");
  const [draftLength, setDraftLength] = useState("Brief");

  // Handle window resize
  useEffect(() => {
    const handleResize = () => setIsCompact(window.innerWidth < 400);
    window.addEventListener("resize", handleResize);
    return () => window.removeEventListener("resize", handleResize);
  }, []);

  const fetchEmailThread = async () => {
    setError(null);
    setServerResponse(null);
    setDraftResponse(null);
    setLoadingFetch(true);

    try {
      if (window.Office && window.Office.context && window.Office.context.mailbox) {
        const item = window.Office.context.mailbox.item;

        // Get conversation ID
        const conversationId = item.conversationId;
        if (!conversationId) {
          throw new Error("No conversation ID found for the selected email.");
        }

        // Function to get email body
        const getBodyHtml = (emailItem: any): Promise<string> =>
          new Promise((resolve) => {
            try {
              emailItem.body.getAsync("html", (result: any) => {
                resolve(result.status === window.Office.AsyncResultStatus.Succeeded ? result.value || "" : "");
              });
            } catch (e) {
              resolve("");
            }
          });

        // Function to get single email details
        const getEmailDetails = async (emailItem: any): Promise<EmailMessage> => {
          const bodyHtml = await getBodyHtml(emailItem);
          return {
            id: emailItem.itemId || `temp-id-${Date.now()}`,
            subject: emailItem.subject || "(no subject)",
            from: emailItem.from?.emailAddress || undefined,
            to: Array.isArray(emailItem.to) ? emailItem.to.map((t: any) => t.emailAddress) : undefined,
            bodyHtml,
            dateTime: emailItem.dateTimeCreated?.toISOString() || undefined,
          };
        };

        // Fetch current email
        const currentEmail = await getEmailDetails(item);
        const threadEmails: EmailMessage[] = [currentEmail];

        // Fetch conversation thread (if supported)
        if (window.Office.context.mailbox.getConversation) {
          const conversation = await new Promise((resolve, reject) => {
            window.Office.context.mailbox.getConversation(conversationId, (result: any) => {
              if (result.status === window.Office.AsyncResultStatus.Succeeded) {
                resolve(result.value);
              } else {
                reject(new Error("Failed to fetch conversation."));
              }
            });
          });

          if (conversation && (conversation as { items: any[] }).items) {
            const convItems = (conversation as { items: any[] }).items;
            for (const convItem of convItems) {
              if (convItem.itemId !== item.itemId) {
                const emailDetails = await getEmailDetails(convItem);
                threadEmails.push(emailDetails);
              }
            }
          }
        }

        setEmails(threadEmails.sort((a, b) => (a.dateTime && b.dateTime ? a.dateTime.localeCompare(b.dateTime) : 0)));
      } else {
        // Demo mode
        await new Promise((r) => setTimeout(r, 700));
        setEmails([
          {
            id: "demo-msg-1",
            subject: "Demo: Welcome to Outlook Add-in",
            from: "alice@example.com",
            to: ["you@contoso.com"],
            bodyHtml: "<p>Hi there — this is the first demo message.</p><p>Regards,<br/>Alice</p>",
            dateTime: new Date().toISOString(),
          },
          {
            id: "demo-msg-2",
            subject: "Re: Demo: Welcome to Outlook Add-in",
            from: "bob@example.com",
            to: ["alice@example.com"],
            bodyHtml: "<p>Thanks for the message, Alice!</p><p>Best,<br/>Bob</p>",
            dateTime: new Date(Date.now() - 3600 * 1000).toISOString(),
          },
        ]);
      }
    } catch (err: any) {
      console.error(err);
      setError("Failed to fetch email thread: " + err.message);
    } finally {
      setLoadingFetch(false);
    }
  };

  const sendToServer = async () => {
    if (!emails.length) {
      setError("No emails loaded. Please fetch emails first.");
      return;
    }

    setError(null);
    setLoadingServer(true);
    setServerResponse(null);
    setDraftResponse(null);

    try {
      const payload = {
        conversationId: window.Office?.context?.mailbox?.item?.conversationId || "demo-conv-1",
        messages: emails.map((email) => ({
          id: email.id,
          subject: email.subject,
          from: email.from,
          to: email.to,
          bodyHtml: email.bodyHtml,
          dateTime: email.dateTime,
        })),
        clientInfo: {
          userPrincipalName: window.Office?.context?.mailbox?.userProfile?.emailAddress || "demo@contoso.com",
          addInVersion: "1.0",
        },
      };

      // Simulate server call (replace with actual fetch to your endpoint)
      await new Promise((r) => setTimeout(r, 1500));

      const fakeResponse: ServerResponse = {
        status: "ok",
        summary: "Processed email thread summary.",
        insights: [
          { id: 1, label: "Action Required", value: "Reply to confirm meeting" },
          { id: 2, label: "Sentiment", value: "Neutral" },
          { id: 3, label: "Priority", value: "Medium" },
        ],
        originalPayload: payload,
        emailSummary: "The thread discusses a meeting arrangement and requires confirmation.",
        categoryName: "Meeting Arrangement",
        addressDetails: ["Room 202", "Conference Call: 555-123-4567"],
        actionItemsList: ["Confirm attendance", "Check room availability"],
      };

      setServerResponse(fakeResponse);
      setIsJsonDialogVisible(true);
    } catch (err: any) {
      console.error(err);
      setError("Server call failed: " + err.message);
    } finally {
      setLoadingServer(false);
    }
  };

  const generateDraftResponse = async () => {
    if (!emails.length || !serverResponse) {
      setError("No emails or server response available.");
      return;
    }

    setLoadingDraft(true);
    setError(null);
    setDraftResponse(null);

    try {
      const draftRequest: DraftRequestPayload = {
        email_content: emails[0].bodyHtml || "",
        tone: draftTone,
        purpose: draftPurpose,
        length: draftLength,
        tenant_id: "demo-tenant",
      };

      await new Promise((r) => setTimeout(r, 1500));

      const fakeDraftResponse: DraftResponse = {
        subject: `Re: ${emails[0].subject}`,
        body: "This is a generated response based on the thread. Please review.",
        greeting: "Hi [Recipient Name],",
        closing: "Best regards,\n[Your Name]",
      };
      setDraftResponse(fakeDraftResponse);

      if (window.Office && window.Office.context && window.Office.context.mailbox) {
        const item = window.Office.context.mailbox.item;
        const toRecipients = item.from ? [item.from.emailAddress] : [];
        const replyToDetails = {
          toRecipients,
          subject: fakeDraftResponse.subject,
          htmlBody: `${fakeDraftResponse.greeting}<br><br>${fakeDraftResponse.body}<br><br>${fakeDraftResponse.closing}`,
        };

        window.Office.context.mailbox.displayNewMessageForm(replyToDetails);
      } else {
        console.warn("Office.js not available. Cannot open new message form.");
        setError("Office.js not available. Cannot open new message form.");
      }
    } catch (err: any) {
      console.error(err);
      setError("Failed to generate draft response: " + err.message);
    } finally {
      setLoadingDraft(false);
    }
  };

  const handleCloseJsonDialog = () => {
    setIsJsonDialogVisible(false);
  };

  return (
    <Box
      sx={{
        p: { xs: rem(8), sm: rem(12) },
        width: "100%",
        maxWidth: { xs: "280px", sm: "320px" },
        minWidth: { xs: "280px", sm: "300px" },
        fontFamily: '"Segoe UI", Roboto, sans-serif',
        backgroundColor: primaryLightColor,
        display: "flex",
        flexDirection: "column",
        height: "100vh",
        overflowY: "auto",
        overflowX: "hidden",
        boxSizing: "border-box",
      }}
    >
      {/* Header */}
      <Box
        sx={{
          display: "flex",
          alignItems: "center",
          justifyContent: "space-between",
          mb: { xs: rem(4), sm: rem(6) },
          p: { xs: rem(4), sm: rem(6) },
          borderRadius: rem(4),
          background: primaryColor,
          color: "white",
          boxShadow: "0 2px 4px rgba(0, 0, 0, 0.1)",
          flexShrink: 0,
        }}
      >
        <Stack direction="row" spacing={1.5} alignItems="center">
          <Avatar sx={{ bgcolor: "rgba(255,255,255,0.2)", width: rem(24), height: rem(24), fontSize: rem(12) }}>
            AI
          </Avatar>
          <Box>
            <Typography variant="subtitle1" sx={{ fontWeight: 600, fontSize: { xs: rem(13), sm: rem(14) } }}>
              Email Thread Processor
            </Typography>
            <Typography variant="caption" sx={{ fontSize: { xs: rem(10), sm: rem(11) }, opacity: 0.8 }}>
              Outlook Add-in
            </Typography>
          </Box>
        </Stack>
        <IconButton disabled sx={{ color: "rgba(255,255,255,0.9)", padding: rem(4) }}>
          <CloudDoneIcon fontSize="small" />
        </IconButton>
      </Box>

      {/* Controls */}
      <Stack
        direction="column"
        spacing={1}
        sx={{
          mb: { xs: rem(4), sm: rem(6) },
          flexShrink: 0,
        }}
      >
        <Button
          variant="contained"
          onClick={fetchEmailThread}
          disabled={loadingFetch}
          sx={{
            borderRadius: rem(4),
            backgroundColor: primaryColor,
            "&:hover": { backgroundColor: secondaryColor },
            fontSize: { xs: rem(11), sm: rem(12) },
            padding: { xs: rem(6), sm: rem(8) },
            textTransform: "none",
            fontWeight: 500,
          }}
          startIcon={loadingFetch ? <CircularProgress size={14} color="inherit" /> : <RefreshIcon fontSize="small" />}
          fullWidth
        >
          {loadingFetch ? "Fetching..." : "Fetch Email Thread"}
        </Button>
        <Button
          variant="outlined"
          startIcon={<SendIcon fontSize="small" />}
          onClick={sendToServer}
          disabled={!emails.length || loadingServer}
          sx={{
            borderRadius: rem(4),
            borderColor: primaryColor,
            color: primaryColor,
            "&:hover": {
              backgroundColor: primaryLightColor,
              borderColor: secondaryColor,
            },
            fontSize: { xs: rem(11), sm: rem(12) },
            padding: { xs: rem(6), sm: rem(8) },
            textTransform: "none",
            fontWeight: 500,
          }}
          fullWidth
        >
          {loadingServer ? <CircularProgress size={14} /> : "Send to Server"}
        </Button>
      </Stack>

      {/* Email Thread Card */}
      <Card
        variant="outlined"
        sx={{
          mb: { xs: rem(4), sm: rem(6) },
          borderRadius: rem(4),
          backgroundColor: "white",
          boxShadow: "0 2px 4px rgba(0, 0, 0, 0.1)",
          flexGrow: 1,
          display: "flex",
          flexDirection: "column",
          overflow: "hidden",
          borderColor: "#e0e0e0",
          minHeight: { xs: rem(200), sm: rem(250) },
        }}
      >
        <CardContent
          sx={{
            display: "flex",
            flexDirection: "column",
            height: "100%",
            p: { xs: rem(6), sm: rem(8) },
            overflowY: "auto",
          }}
        >
          <Stack direction="row" justifyContent="space-between" alignItems="center" sx={{ mb: rem(4), flexShrink: 0 }}>
            <Box>
              <Typography variant="subtitle2" sx={{ fontWeight: 600, fontSize: { xs: rem(12), sm: rem(13) } }}>
                Email Thread
              </Typography>
              <Typography variant="caption" color="text.secondary" sx={{ fontSize: { xs: rem(10), sm: rem(11) } }}>
                Messages in conversation
              </Typography>
            </Box>
            {emails.length > 0 ? (
              <Stack direction="row" alignItems="center" spacing={0.5}>
                <CheckCircleOutlineIcon sx={{ color: successColor, fontSize: "small" }} />
                <Typography variant="caption" color="text.secondary" sx={{ fontSize: { xs: rem(10), sm: rem(11) } }}>
                  {emails.length} Loaded
                </Typography>
              </Stack>
            ) : (
              <Typography variant="caption" color="text.secondary" sx={{ fontSize: { xs: rem(10), sm: rem(11) } }}>
                Not Loaded
              </Typography>
            )}
          </Stack>

          <Divider sx={{ my: rem(4), flexShrink: 0 }} />

          {error && (
            <Alert
              severity="error"
              sx={{
                mb: rem(4),
                fontSize: { xs: rem(11), sm: rem(12) },
                borderRadius: rem(4),
                flexShrink: 0,
              }}
            >
              {error}
            </Alert>
          )}

          {!emails.length && (
            <Box
              sx={{
                flexGrow: 1,
                display: "flex",
                alignItems: "center",
                justifyContent: "center",
                textAlign: "center",
              }}
            >
              <Typography variant="body2" color="text.secondary" sx={{ fontSize: { xs: rem(11), sm: rem(12) } }}>
                Click <strong>Fetch Email Thread</strong> to retrieve the conversation.
              </Typography>
            </Box>
          )}

          {emails.length > 0 && (
            <Box
              sx={{
                flexGrow: 1,
                overflowY: "auto",
                maxHeight: { xs: rem(300), sm: rem(400) },
                mb: rem(4),
              }}
            >
              <List sx={{ p: 0 }}>
                {emails.map((email, index) => (
                  <ListItem
                    key={email.id}
                    sx={{
                      flexDirection: "column",
                      alignItems: "flex-start",
                      p: rem(6),
                      mb: index < emails.length - 1 ? rem(4) : 0,
                      border: `1px solid #e0e0e0`,
                      borderRadius: rem(4),
                      backgroundColor: primaryLightColor,
                    }}
                  >
                    <Typography
                      variant="body1"
                      sx={{
                        fontWeight: 600,
                        mb: 0.5,
                        overflowWrap: "break-word",
                        fontSize: { xs: rem(12), sm: rem(13) },
                      }}
                    >
                      {email.subject}
                    </Typography>
                    <Typography
                      variant="caption"
                      color="text.secondary"
                      sx={{
                        display: "block",
                        mb: 0.5,
                        fontSize: { xs: rem(10), sm: rem(11) },
                      }}
                    >
                      <EmailIcon sx={{ fontSize: "small", mr: 0.5, verticalAlign: "middle" }} />
                      From: {email.from || "-"} | {email.dateTime ? new Date(email.dateTime).toLocaleString() : "-"}
                    </Typography>
                    <Box
                      sx={{
                        fontSize: { xs: rem(11), sm: rem(12) },
                        "& p": { margin: 0 },
                        overflowY: "auto",
                        maxHeight: rem(100),
                        width: "100%",
                      }}
                      dangerouslySetInnerHTML={{ __html: email.bodyHtml || "<i>No body available</i>" }}
                    />
                  </ListItem>
                ))}
              </List>
            </Box>
          )}

          {serverResponse && (
            <Box
              sx={{
                flexShrink: 0,
              }}
            >
              <Typography
                variant="subtitle2"
                sx={{
                  mt: 2,
                  fontWeight: 600,
                  fontSize: { xs: rem(12), sm: rem(13) },
                  flexShrink: 0,
                }}
              >
                Server Response
              </Typography>
              <Box
                sx={{
                  mt: 1,
                  p: rem(6),
                  border: `1px solid #e0e0e0`,
                  borderRadius: rem(4),
                  backgroundColor: primaryLightColor,
                  maxHeight: { xs: rem(200), sm: rem(250) },
                  overflowY: "auto",
                }}
              >
                <Typography variant="body2" sx={{ fontSize: { xs: rem(11), sm: rem(12) } }}>
                  <strong>Summary:</strong> {serverResponse.summary}
                </Typography>
                {serverResponse.insights && serverResponse.insights.length > 0 && (
                  <>
                    <Typography
                      variant="body2"
                      sx={{
                        mt: 1,
                        fontWeight: 600,
                        fontSize: { xs: rem(11), sm: rem(12) },
                      }}
                    >
                      Insights:
                    </Typography>
                    <List dense sx={{ p: 0 }}>
                      {serverResponse.insights.map((insight) => (
                        <ListItem key={insight.id} sx={{ p: 0 }}>
                          <Typography variant="body2" sx={{ fontSize: { xs: rem(11), sm: rem(12) } }}>
                            {insight.label}: {insight.value}
                          </Typography>
                        </ListItem>
                      ))}
                    </List>
                  </>
                )}
                {serverResponse.emailSummary && (
                  <Typography
                    variant="body2"
                    sx={{
                      mt: 1,
                      fontSize: { xs: rem(11), sm: rem(12) },
                    }}
                  >
                    <strong>Email Summary:</strong> {serverResponse.emailSummary}
                  </Typography>
                )}
                {serverResponse.categoryName && (
                  <Typography
                    variant="body2"
                    sx={{
                      mt: 1,
                      fontSize: { xs: rem(11), sm: rem(12) },
                    }}
                  >
                    <strong>Category:</strong> {serverResponse.categoryName}
                  </Typography>
                )}
                {serverResponse.addressDetails && serverResponse.addressDetails.length > 0 && (
                  <>
                    <Typography
                      variant="body2"
                      sx={{
                        mt: 1,
                        fontWeight: 600,
                        fontSize: { xs: rem(11), sm: rem(12) },
                      }}
                    >
                      Address Details:
                    </Typography>
                    <List dense sx={{ p: 0 }}>
                      {serverResponse.addressDetails.map((address, index) => (
                        <ListItem key={index} sx={{ p: 0 }}>
                          <Typography variant="body2" sx={{ fontSize: { xs: rem(11), sm: rem(12) } }}>
                            {address}
                          </Typography>
                        </ListItem>
                      ))}
                    </List>
                  </>
                )}
                {serverResponse.actionItemsList && serverResponse.actionItemsList.length > 0 && (
                  <>
                    <Typography
                      variant="body2"
                      sx={{
                        mt: 1,
                        fontWeight: 600,
                        fontSize: { xs: rem(11), sm: rem(12) },
                      }}
                    >
                      Action Items:
                    </Typography>
                    <List dense sx={{ p: 0 }}>
                      {serverResponse.actionItemsList.map((item, index) => (
                        <ListItem key={index} sx={{ p: 0 }}>
                          <Typography variant="body2" sx={{ fontSize: { xs: rem(11), sm: rem(12) } }}>
                            {item}
                          </Typography>
                        </ListItem>
                      ))}
                    </List>
                  </>
                )}
              </Box>

              {/* Draft Response Options Moved Below */}
              <Typography
                variant="subtitle2"
                sx={{
                  mt: 2,
                  fontWeight: 600,
                  fontSize: { xs: rem(12), sm: rem(13) },
                  flexShrink: 0,
                }}
              >
                Draft Response Options:
              </Typography>
              <Stack
                direction="column"
                spacing={1}
                sx={{
                  mt: 1,
                  flexShrink: 0,
                }}
              >
                <TextField
                  select
                  label="Tone"
                  value={draftTone}
                  onChange={(e) => setDraftTone(e.target.value)}
                  SelectProps={{ native: true }}
                  variant="outlined"
                  size="small"
                >
                  <option value="Professional">Professional</option>
                  <option value="Friendly">Friendly</option>
                  <option value="Formal">Formal</option>
                  <option value="Casual">Casual</option>
                </TextField>
                <TextField
                  select
                  label="Purpose"
                  value={draftPurpose}
                  onChange={(e) => setDraftPurpose(e.target.value)}
                  SelectProps={{ native: true }}
                  variant="outlined"
                  size="small"
                >
                  <option value="Acknowledge">Acknowledge</option>
                  <option value="Inform">Inform</option>
                  <option value="Request">Request</option>
                  <option value="Confirm">Confirm</option>
                </TextField>
                <TextField
                  select
                  label="Length"
                  value={draftLength}
                  onChange={(e) => setDraftLength(e.target.value)}
                  SelectProps={{ native: true }}
                  variant="outlined"
                  size="small"
                >
                  <option value="Brief">Brief</option>
                  <option value="Concise">Concise</option>
                  <option value="Detailed">Detailed</option>
                </TextField>
              </Stack>

              <Stack
                direction="column"
                spacing={1}
                sx={{
                  mt: 1,
                  flexShrink: 0,
                }}
              >
                <Button
                  variant="contained"
                  onClick={generateDraftResponse}
                  disabled={!emails.length || !serverResponse || loadingDraft}
                  sx={{
                    borderRadius: rem(4),
                    backgroundColor: primaryColor,
                    "&:hover": { backgroundColor: secondaryColor },
                    fontSize: { xs: rem(11), sm: rem(12) },
                    padding: { xs: rem(6), sm: rem(8) },
                    textTransform: "none",
                    fontWeight: 500,
                  }}
                  startIcon={loadingDraft ? <CircularProgress size={14} color="inherit" /> : <AutorenewIcon fontSize="small" />}
                  fullWidth
                >
                  {loadingDraft ? "Generating Draft..." : "Generate Draft Response"}
                </Button>
                <Button
                  variant="outlined"
                  startIcon={<DescriptionIcon fontSize="small" />}
                  onClick={() => setIsJsonDialogVisible(true)}
                  disabled={!serverResponse}
                  sx={{
                    borderRadius: rem(4),
                    borderColor: primaryColor,
                    color: primaryColor,
                    "&:hover": {
                      backgroundColor: primaryLightColor,
                      borderColor: secondaryColor,
                    },
                    fontSize: { xs: rem(11), sm: rem(12) },
                    padding: { xs: rem(6), sm: rem(8) },
                    textTransform: "none",
                    fontWeight: 500,
                  }}
                  fullWidth
                >
                  View Raw JSON
                </Button>
              </Stack>
            </Box>
          )}
        </CardContent>
      </Card>

      {/* JSON Dialog */}
      <Dialog
        open={isJsonDialogVisible}
        onClose={handleCloseJsonDialog}
        aria-labelledby="json-dialog-title"
        maxWidth="md"
        fullWidth
      >
        <DialogTitle id="json-dialog-title">
          Raw JSON Response
          <IconButton
            aria-label="close"
            onClick={handleCloseJsonDialog}
            sx={{ position: "absolute", right: 8, top: 8, color: (theme) => theme.palette.grey[500] }}
          >
            <CloseIcon />
          </IconButton>
        </DialogTitle>
        <DialogContent>
          <Box
            component="pre"
            sx={{
              p: rem(2),
              borderRadius: rem(4),
              maxHeight: rem(400),
              overflowY: "auto",
              backgroundColor: "#1A2526",
              color: "#E6EEF8",
              fontSize: rem(11),
              fontFamily: '"Consolas", monospace',
              lineHeight: 1.4,
              width: "100%",
            }}
          >
            {serverResponse ? JSON.stringify(serverResponse, null, 2) : "No response yet."}
          </Box>
        </DialogContent>
      </Dialog>
    </Box>
  );
}