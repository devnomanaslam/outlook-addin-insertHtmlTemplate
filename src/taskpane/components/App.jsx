import React, { useState } from "react";
// import "./App.css";

const App = () => {
  const [htmlContent, setHtmlContent] = useState("");
  const [isLoading, setIsLoading] = useState(false);
  const [message, setMessage] = useState(null);

  const insertHtml = async () => {
    if (!htmlContent.trim()) {
      setMessage({
        type: "warning",
        content: "Please enter some HTML content to insert."
      });
      return;
    }

    setIsLoading(true);
    setMessage(null);

    try {
      // Get the current item (email message)
      const item = Office.context.mailbox.item;
      
      // if (item.itemType === Office.MailboxEnums.ItemType.MessageCompose) {
        // For compose mode, insert HTML into the body
        await item.body.setAsync(htmlContent, { coercionType: Office.CoercionType.Html });
        
        setMessage({
          type: "success",
          content: "HTML content has been successfully inserted into the message body!"
        });
        
        // Clear the textarea after successful insertion
        setHtmlContent("");
      // } else {
      //   setMessage({
      //     type: "error",
      //     content: "This add-in only works in compose mode. Please create a new message or reply to an existing one."
      //   });
      // }
    } catch (error) {
      console.error("Error inserting HTML:", error);
      setMessage({
        type: "error",
        content: `Failed to insert HTML: ${error.message || "Unknown error occurred"}`
      });
    } finally {
      setIsLoading(false);
    }
  };

  const clearMessage = () => {
    setMessage(null);
  };

  const sampleHtml = `<div style="background-color: #f0f0f0; padding: 20px; border-radius: 8px; margin: 10px 0;">
  <h2 style="color: #0078d4; margin-top: 0;">Sample HTML Content</h2>
  <p>This is a sample HTML block that you can use as a starting point.</p>
  <ul>
    <li>Custom styling</li>
    <li>Formatted content</li>
    <li>Professional appearance</li>
  </ul>
  <p style="color: #666; font-style: italic;">Feel free to modify this content!</p>
</div>`;

  const insertSampleHtml = () => {
    setHtmlContent(sampleHtml);
    setMessage(null);
  };

  // Basic inline styles for testing
  const styles = {
    container: {
      padding: "16px",
      maxWidth: "100%",
      height: "100vh",
      overflow: "auto",
      backgroundColor: "#faf9f8",
      fontFamily: "-apple-system, BlinkMacSystemFont, 'Segoe UI', sans-serif"
    },
    card: {
      background: "white",
      borderRadius: "8px",
      boxShadow: "0 2px 8px rgba(0, 0, 0, 0.1)",
      marginBottom: "16px",
      border: "1px solid #edebe9"
    },
    header: {
      padding: "20px",
      display: "flex",
      alignItems: "flex-start",
      gap: "16px"
    },
    title: {
      fontSize: "20px",
      fontWeight: "600",
      color: "#323130",
      marginBottom: "8px"
    },
    description: {
      color: "#605e5c",
      fontSize: "14px"
    },
    content: {
      padding: "20px"
    },
    textarea: {
      width: "100%",
      minHeight: "200px",
      padding: "12px",
      border: "1px solid #c8c6c4",
      borderRadius: "4px",
      fontFamily: "Consolas, 'Courier New', monospace",
      fontSize: "12px",
      resize: "vertical"
    },
    buttonGroup: {
      display: "flex",
      gap: "8px",
      flexWrap: "wrap",
      marginTop: "16px"
    },
    button: {
      padding: "8px 16px",
      border: "1px solid transparent",
      borderRadius: "4px",
      fontSize: "14px",
      fontWeight: "500",
      cursor: "pointer",
      display: "inline-flex",
      alignItems: "center",
      gap: "8px"
    },
    primaryButton: {
      backgroundColor: "#0078d4",
      color: "white",
      borderColor: "#0078d4"
    },
    secondaryButton: {
      backgroundColor: "white",
      color: "#0078d4",
      borderColor: "#0078d4"
    },
    messageBar: {
      padding: "12px 16px",
      borderRadius: "6px",
      marginBottom: "16px",
      fontSize: "14px",
      display: "flex",
      alignItems: "center",
      justifyContent: "space-between"
    },
    successMessage: {
      backgroundColor: "#dff6dd",
      border: "1px solid #107c10",
      color: "#107c10"
    },
    errorMessage: {
      backgroundColor: "#fde7e9",
      border: "1px solid #d13438",
      color: "#d13438"
    },
    warningMessage: {
      backgroundColor: "#fff4ce",
      border: "1px solid #ffaa44",
      color: "#8a5700"
    }
  };

  return (
    <div style={styles.container}>

      {message && (
        <div style={{
          ...styles.messageBar,
          ...(message.type === "success" ? styles.successMessage : 
              message.type === "error" ? styles.errorMessage : 
              styles.warningMessage)
        }}>
          <div>{message.content}</div>
          <button 
            onClick={clearMessage}
            style={{ background: "none", border: "none", fontSize: "18px", cursor: "pointer" }}
          >
            ×
          </button>
        </div>
      )}

      <div style={styles.card}>
        <div style={styles.content}>
          <div style={{ marginBottom: "12px" }}>
            <label style={{ display: "block", fontWeight: "600", marginBottom: "8px" }}>
              Paste your HTML here:
            </label>
            <textarea
              value={htmlContent}
              onChange={(e) => setHtmlContent(e.target.value)}
              placeholder="<div>Your HTML content here...</div>"
              style={styles.textarea}
              rows="10"
            />
          </div>
          
          <div style={styles.buttonGroup}>
            <button
              style={{ ...styles.button, ...styles.primaryButton }}
              onClick={insertHtml}
              disabled={isLoading || !htmlContent.trim()}
            >
              {isLoading ? (
                <>
                  <span>⏳</span>
                  Inserting...
                </>
              ) : (
                <>
                  <span>📄</span>
                  Insert HTML
                </>
              )}
            </button>
            
            <button
              style={{ ...styles.button, ...styles.secondaryButton }}
              onClick={insertSampleHtml}
              disabled={isLoading}
            >
              <span>💡</span>
              Insert Sample HTML
            </button>
            
            <button
              style={styles.button}
              onClick={() => {
                setHtmlContent("");
                setMessage(null);
              }}
              disabled={isLoading}
            >
              Clear
            </button>
          </div>
        </div>
      </div>

      <div style={styles.card}>
        <div style={styles.content}>
          <h3 style={{ fontSize: "16px", fontWeight: "600", marginBottom: "16px" }}>Instructions</h3>
          <div style={{ display: "flex", flexDirection: "column", gap: "12px" }}>
            <div style={{ display: "flex", alignItems: "flex-start", gap: "12px" }}>
              <span style={{ color: "#107c10", fontWeight: "bold" }}>✓</span>
              <span style={{ fontSize: "13px", color: "#605e5c" }}>
                This add-in works in compose mode (new message, reply, or forward)
              </span>
            </div>
            <div style={{ display: "flex", alignItems: "flex-start", gap: "12px" }}>
              <span style={{ color: "#107c10", fontWeight: "bold" }}>✓</span>
              <span style={{ fontSize: "13px", color: "#605e5c" }}>
                HTML content will replace the current message body
              </span>
            </div>
            <div style={{ display: "flex", alignItems: "flex-start", gap: "12px" }}>
              <span style={{ color: "#ffaa44", fontWeight: "bold" }}>⚠</span>
              <span style={{ fontSize: "13px", color: "#605e5c" }}>
                Make sure your HTML is valid and properly formatted
              </span>
            </div>
          </div>
        </div>
      </div>
    </div>
  );
};

export default App;