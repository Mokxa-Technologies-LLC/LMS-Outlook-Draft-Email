package org.joget.mokxa;

import java.io.InputStream;
import java.net.URLEncoder;
import java.nio.charset.StandardCharsets;
import java.sql.*;
import java.time.LocalDateTime;
import java.time.ZonedDateTime;
import java.time.format.DateTimeFormatter;
import java.util.*;
import org.apache.commons.io.IOUtils;
import org.apache.commons.lang3.StringUtils;
import org.apache.http.client.fluent.Content;
import org.apache.http.client.fluent.Request;
import org.apache.http.entity.ContentType;
import org.joget.apps.app.model.AppDefinition;
import org.joget.apps.app.service.AppPluginUtil;
import org.joget.commons.util.SecurityUtil;
import org.joget.plugin.base.Plugin;
import org.joget.plugin.base.PluginManager;
import org.joget.workflow.model.WorkflowAssignment;
import org.joget.workflow.model.service.WorkflowManager;
import org.json.JSONArray;
import org.json.JSONObject;
import com.fasterxml.jackson.databind.JsonNode;
import com.fasterxml.jackson.databind.ObjectMapper;
import org.joget.api.annotations.Operation;
import org.joget.api.annotations.Param;
import org.joget.api.annotations.Response;
import org.joget.api.annotations.Responses;
import org.joget.api.model.ApiPluginAbstract;
import org.joget.api.model.ApiResponse;
import org.joget.apps.app.service.AppUtil;
import org.joget.commons.util.LogUtil;

public class OutlookDraftWithMatterApi extends ApiPluginAbstract {

    private static final String TAG = "OutlookDraftWithMatterApi";
    private static final ObjectMapper objectMapper = new ObjectMapper();

    @Override
    public String getIcon() {
        return "<i class=\"fas fa-envelope\"></i>";
    }

    @Override
    public String getTag() {
        return "outlook/draft";
    }

    @Override
    public String getName() {
        return getClass().getName();
    }

    @Override
    public String getVersion() {
        return "1.0.0";
    }

    @Override
    public String getDescription() {
        return "Creates an Outlook draft email with a Matter ID extended property and returns the webLink for redirection.";
    }

    @Override
    public String getLabel() {
        return "Outlook Draft with Matter ID";
    }

    @Override
    public String getPropertyOptions() {
        return "";
    }

    @Operation(
            path = "/create",
            summary = "Create Outlook Draft with Matter ID",
            type = Operation.MethodType.POST,
            description = "Creates a draft email with the given Matter ID as an extended property."
    )
    @Responses({
            @Response(responseCode = 200, description = "Success"),
            @Response(responseCode = 400, description = "Bad Request"),
            @Response(responseCode = 401, description = "Unauthorized"),
            @Response(responseCode = 500, description = "Server Error")
    })
    public ApiResponse createDraft(
            @Param(value = "userEmail", required = true) String userEmail,
            @Param(value = "matterId", required = true) String matterId,
            @Param(value = "extendedPropertyGuid", required = true) String extendedPropertyGuid,
            @Param(value = "extendedPropertyName", required = true) String extendedPropertyName,
            @Param(value = "toEmail", required = true) String toEmail,
            @Param(value = "subject", required = false) String subject,
            @Param(value = "durationSeconds", required = false) String durationSeconds,
            @Param(value = "currentUser", required = true) String currentUser,
            @Param(value = "body", required = false) String body
    ) {
        try {
            //LogUtil.info(TAG, "=== createDraft START ===");
            //LogUtil.info(TAG, "userEmail: " + userEmail + ", matterId: " + matterId);

            // 1. Get access token from database
            String accessToken = getAccessTokenFromDatabase(userEmail);
            if (accessToken == null) {
                return new ApiResponse(401, "No valid access token found for user: " + userEmail);
            }

            // 2. Build extended property ID
            String extendedPropId = buildExtendedPropertyId(extendedPropertyGuid, extendedPropertyName);
            if (extendedPropId == null) {
                return new ApiResponse(400, "Invalid extended property GUID or name");
            }

            // 3. Create draft email via Graph API
            String draftJson = createDraftEmail(accessToken, toEmail, subject, body, extendedPropId, matterId);
            if (draftJson == null) {
                return new ApiResponse(500, "Failed to create draft email. Check Graph API response.");
            }

            // 4. Parse response to get webLink and other metadata
            JsonNode draftNode = objectMapper.readTree(draftJson);
            String webLink = draftNode.path("webLink").asText();
            if (StringUtils.isBlank(webLink)) {
                return new ApiResponse(500, "Draft created but no webLink returned.");
            }

            // 5. Store draft metadata in database (optional, for tracking)
            //storeDraftInDatabase(draftNode, userEmail, matterId);

            // Store email record
            String emailRecordId = draftNode.path("id").asText();
            String emailInternetMessageId = draftNode.path("internetMessageId").asText();
            String conversationId = draftNode.path("conversationId").asText(); // ← ADD

            String timeRecordId = null;
           // Store time record
            if (StringUtils.isNotBlank(durationSeconds)) {
                int secs = Integer.parseInt(durationSeconds);
                String duration = toHHMMSS(secs);
                timeRecordId= storeTimeRecord(emailRecordId, matterId, duration, subject,currentUser,emailInternetMessageId,conversationId);
                if(timeRecordId != null) {
                    executeBillingCalculationTool(duration,timeRecordId,matterId,"yes",currentUser);
                }
            }



            // 6. Return success with redirect URL
            Map<String, Object> result = new HashMap<>();
            result.put("webLink", webLink);
            result.put("message", "Draft created successfully. Redirect to the URL to edit and send.");
            //LogUtil.info(TAG, "Draft created, webLink: " + webLink);
            return new ApiResponse(200, result);

        } catch (Exception e) {
            LogUtil.error(TAG, e, "Error in createDraft");
            return new ApiResponse(500, "Internal error: " + e.getMessage());
        } finally {
            //LogUtil.info(TAG, "=== createDraft END ===");
        }
    }


    private String getAccessTokenFromDatabase(String userIdentifier) throws Exception {
        Connection conn = null;
        PreparedStatement ps = null;
        ResultSet rs = null;
        try {
            conn = getConnection();
            String sql = "SELECT access_token_debug, expires_at " +
                    "FROM graph_auth " +
                    "WHERE status = 'ACTIVE' " +
                    "AND (joget_username = ? OR ms_upn = ?) " +
                    "LIMIT 1";
            ps = conn.prepareStatement(sql);
            ps.setString(1, userIdentifier);
            ps.setString(2, userIdentifier);
            rs = ps.executeQuery();
            if (rs.next()) {
                String tokenField = rs.getString("access_token_debug");
                Timestamp expiresAt = rs.getTimestamp("expires_at");

                if (expiresAt != null && System.currentTimeMillis() >= expiresAt.getTime()) {
                    //LogUtil.info(TAG, "Expires at: " + expiresAt);
                    //LogUtil.info(TAG, System.currentTimeMillis() + " expires at: " + expiresAt.getTime());
                    LogUtil.warn(TAG, "Token expired for user: " + userIdentifier);
                    return null;
                }

                return extractAccessToken(tokenField);
            }
        } finally {
            closeResources(rs, ps, conn);
        }
        return null;
    }

    private String extractAccessToken(String tokenField) {
        if (StringUtils.isBlank(tokenField)) return null;
        String trimmed = tokenField.trim();
        if (trimmed.startsWith("{")) {
            try {
                JSONObject json = new JSONObject(trimmed);
                return json.optString("access_token", null);
            } catch (Exception e) {
                LogUtil.warn(TAG, "Error parsing JSON token, using as plain text");
            }
        }
        return trimmed;
    }

    private String buildExtendedPropertyId(String guid, String name) {
        if (StringUtils.isBlank(guid) || StringUtils.isBlank(name)) return null;
        // Format: String {GUID} Name 'name'
        return "String {" + guid + "} Name " + name;
    }

    private String createDraftEmail(String accessToken, String toEmail, String subject, String body,
                                    String extendedPropId, String matterId) throws Exception {
        JSONObject message = new JSONObject();
        message.put("subject", subject != null ? subject : "(no subject)");

        JSONObject bodyObj = new JSONObject();
        bodyObj.put("contentType", "HTML");
        bodyObj.put("content", body != null ? body : "");
        message.put("body", bodyObj);

        JSONArray toRecipients = new JSONArray();

        if (StringUtils.isNotBlank(toEmail)) {
            String[] emails = toEmail.split(";");

            for (String email : emails) {
                String cleanEmail = StringUtils.trimToEmpty(email);

                if (StringUtils.isNotBlank(cleanEmail)) {
                    JSONObject recipient = new JSONObject();
                    JSONObject emailAddr = new JSONObject();

                    emailAddr.put("address", cleanEmail);
                    recipient.put("emailAddress", emailAddr);

                    toRecipients.put(recipient);
                }
            }
        }

        message.put("toRecipients", toRecipients);

        JSONArray extendedProps = new JSONArray();
        JSONObject prop = new JSONObject();
        prop.put("id", extendedPropId);
        prop.put("value", matterId);
        extendedProps.put(prop);
        message.put("singleValueExtendedProperties", extendedProps);

        String jsonPayload = message.toString();

        //LogUtil.info(getClass().getName(),jsonPayload);

        String url = "https://graph.microsoft.com/v1.0/me/messages";
        Content response = Request.Post(url)
                .addHeader("Authorization", "Bearer " + accessToken)
                .addHeader("Content-Type", "application/json")
                .bodyString(jsonPayload, ContentType.APPLICATION_JSON)
                .execute()
                .returnContent();
        return response.asString();
    }

    private Connection getConnection() throws Exception {
        javax.sql.DataSource ds = (javax.sql.DataSource) AppUtil.getApplicationContext().getBean("setupDataSource");
        if (ds == null) throw new Exception("Datasource 'setupDataSource' not found");
        return ds.getConnection();
    }

    private void closeResources(ResultSet rs, PreparedStatement ps, Connection conn) {
        try { if (rs != null) rs.close(); } catch (Exception e) {}
        try { if (ps != null) ps.close(); } catch (Exception e) {}
        try { if (conn != null) conn.close(); } catch (Exception e) {}
    }

    private String getCurrentUsername() {
        try {
            return org.joget.workflow.util.WorkflowUtil.getCurrentUsername();
        } catch (Exception e) {
            return "";
        }
    }


    private String storeTimeRecord(String emailId, String matterId, String duration, String subject,String currentUser, String internetMessageId, String conversationId) throws Exception {
        Connection conn = null;
        PreparedStatement ps = null;
        String recordId = null;
        try {
            conn = getConnection();
            String timeId = AppUtil.idGenerator("timer", "TM-??????", false, getName());
            String description = "Email drafted: " + (subject != null ? subject : "(no subject)");
            String today = java.time.LocalDate.now().toString(); // yyyy-MM-dd
            String sql = "INSERT INTO app_fd_lms_time_record " +
                    "(id, dateCreated, dateModified, c_duration,c_duration_raw, c_matter_id, c_email_id, c_email_conversation_id,c_email_subject,c_activity_type, c_details, c_source, c_billable , c_date_of_capturing, c_user,c_email_internet_message_id) " +
                    "VALUES (?, NOW(), NOW(), ?, ?, ?, ?, ?, ?,?,? , ?, ?, ?, ?, ?)";
            ps = conn.prepareStatement(sql);
            ps.setString(1, timeId);
            ps.setString(2, duration);
            ps.setString(3, duration);
            ps.setString(4, matterId);
            ps.setString(5, emailId);
            ps.setString(6, conversationId);
            ps.setString(7, subject);
            ps.setString(8, "EMAIL");
            ps.setString(9, description);
            ps.setString(10, "email_draft");
            ps.setString(11, "yes");
            ps.setString(12, today);
            ps.setString(13, currentUser);
            ps.setString(14, internetMessageId);
            ps.executeUpdate();
            recordId=timeId;
        } finally {
            closeResources(null, ps, conn);
        }

        return recordId;
    }

    private String toHHMMSS(int totalSeconds) {
        int h = totalSeconds / 3600;
        int m = (totalSeconds % 3600) / 60;
        int s = totalSeconds % 60;
        return String.format("%02d:%02d:%02d", h, m, s);
    }

    public void executeBillingCalculationTool(String duration, String timeId, String matterId, String billable, String username) {

        try {
            AppDefinition appDef = AppUtil.getCurrentAppDefinition();

            PluginManager pluginManager = (PluginManager) AppUtil.getApplicationContext().getBean("pluginManager");

            Plugin plugin = pluginManager.getPlugin("org.mokxa.plugins.BillingCalculation");

            WorkflowManager workflowManager = (WorkflowManager) AppUtil.getApplicationContext().getBean("workflowManager");

            WorkflowAssignment assignment = workflowManager.getMockAssignment(timeId);

            if (assignment == null) {
                assignment = new WorkflowAssignment();
                assignment.setProcessId(timeId);
            }

            Map properties = null;
            properties = AppPluginUtil.getDefaultProperties(plugin, properties, appDef, assignment);


            properties.put("duration", duration);
            properties.put("timeId",timeId );
            properties.put("matterId", matterId);
            properties.put("billable", billable);
            properties.put("debugMode", "true");

            properties.put("username", username);

            //LogUtil.info(getName(), "Executing Billing Calculation  Tool with props: " + properties);
            plugin.execute(properties);
            //LogUtil.info(getName(), "Billing Calculation tool execution Completed");

        } catch (Exception e) {
            LogUtil.error(getName(), e, "Billing Calculation tool execution failed");
        }
    }



}