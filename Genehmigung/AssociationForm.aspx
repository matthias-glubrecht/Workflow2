<%@ Page Inherits="Microsoft.SharePoint.WebPartPages.WebPartPage, Microsoft.SharePoint, Version=15.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c" MasterPageFile="~masterurl/default.master" Language="C#" %>
<%@ Register TagPrefix="Utilities" Namespace="Microsoft.SharePoint.Utilities" Assembly="Microsoft.SharePoint, Version=15.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c" %>
<%@ Register TagPrefix="WebPartPages" Namespace="Microsoft.SharePoint.WebPartPages" Assembly="Microsoft.SharePoint, Version=15.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c" %>
<%@ Register TagPrefix="SharePoint" Namespace="Microsoft.SharePoint.WebControls" Assembly="Microsoft.SharePoint, Version=15.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c" %>
<%@ Register Tagprefix="WorkflowServices" Namespace="Microsoft.SharePoint.WorkflowServices.ApplicationPages" Assembly="Microsoft.SharePoint.WorkflowServices.ApplicationPages, Version=15.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c" %>

<asp:Content ID="Content1" ContentPlaceHolderId="PlaceHolderAdditionalPageHead" runat="server">
    <SharePoint:ScriptLink Name="clienttemplates.js" runat="server" LoadAfterUI="true" Localizable="false" />
    <SharePoint:ScriptLink Name="clientforms.js" runat="server" LoadAfterUI="true" Localizable="false" />
    <SharePoint:ScriptLink Name="clientpeoplepicker.js" runat="server" LoadAfterUI="true" Localizable="false" />
    <SharePoint:ScriptLink Name="autofill.js" runat="server" LoadAfterUI="true" Localizable="false" />
    <SharePoint:ScriptLink Name="sp.js" runat="server" LoadAfterUI="true" Localizable="false" />
    <SharePoint:ScriptLink Name="sp.runtime.js" runat="server" LoadAfterUI="true" Localizable="false" />
    <SharePoint:ScriptLink Name="sp.core.js" runat="server" LoadAfterUI="true" Localizable="false" />
</asp:Content>

<asp:Content ID="Content4" ContentPlaceHolderId="PlaceHolderPageTitleInTitleArea" runat="server">
    Association Form für den Genehmiguungsworkflow
</asp:Content>

<%--    
        IMPORTANT NOTE: 
        Be sure to update the AssociationUrl property value to the URL of the custom association form.  
        The AssociationUrl property can be updated from the workflow's property grid.
--%>

<asp:Content ID="Content5" ContentPlaceHolderId="PlaceHolderMain" runat="server">
<%--    
        The following sample code creates a simple custom workflow association form that allows users to 
    set workflow parameter values when adding or editing a list workflow association. 
--%>

    <WorkflowServices:WorkflowAssociationFormContextControl ID="WorkflowAssociationFormContextControl1" runat="server" />
    
    <h1><label id="wfHeader"></label></h1>

    <div>
        <table>
            <tr><td colspan="2">String:<br /><textarea id="strInput" rows="1" cols="50"></textarea><br /><br /></td></tr>
            <tr><td colspan="2">Integer:<br /><textarea id="intInput" rows="1" cols="50"></textarea><br /><br /></td></tr>
            <tr><td colspan="2">DateTime: <SharePoint:DateTimeControl ID="dateTimeInput" DatePickerFrameUrl="../_layouts/15/iframe.aspx" LocaleId="1033"   DateOnly="false" runat="server"  /><br /><br /></td></tr>
            <tr>
                <td colspan="2">
                    Genehmigende Person:<br />
                    <div id="peoplePickerDiv"></div>
                    <br /><br />
                </td>
            </tr>
            <tr>
                <td><button id="Save" onclick="return runAssocWFTask()">Save</button></td>
                <td><button id="Cancel" onclick="location.href = cancelRedirectUrl; return false;">Cancel</button></td>
            </tr>
        </table>

        <script type="text/javascript">
			var errorMessage = "An error occured when saving the workflow association.";
			var dlg = null;
			var complete = 0;
			var CID_O15WorkflowTask = "0x0108003365C4474CAE8C42BCE396314E88E51F";

			// Initialize the people picker control
			function initializePeoplePicker() {
				// Create a schema to store picker properties
				var schema = {};
				schema['PrincipalAccountType'] = 'User,DL,SecGroup,SPGroup';
				schema['SearchPrincipalSource'] = 15;
				schema['ResolvePrincipalSource'] = 15;
				schema['AllowMultipleValues'] = false;
				schema['MaximumEntitySuggestions'] = 50;
				schema['Width'] = '280px';

				// Render and initialize the picker
				SPClientPeoplePicker_InitStandaloneControlWrapper('peoplePickerDiv', null, schema);
			}

			// ---------- Entry point from Save button click ----------
			function runAssocWFTask() {
				// Resolve users in user fields before running validation
				var peoplePickerDict = SPClientPeoplePicker.SPClientPeoplePickerDict;
				for (var pickerId in peoplePickerDict) {
					peoplePickerDict[pickerId].AddUnresolvedUserFromEditor(false);
					peoplePickerDict[pickerId].ResolveAllUsers();
				}

				var form = SPClientForms.ClientFormManager.GetClientForm('Workflow');
				if (form.SubmitClientForm()) {
					// Validation errors, don't submit the form yet. 
					return false;
				}

				var button = document.getElementById("Save");
				var cb = new SP.Utilities.CommandBlock(null, associateWF, assocComplete);
				var task = new SP.Utilities.Task(button, SP.Utilities.Task.TaskType.autoCancel, 0, cb, inProgressDialog, null, null);
				task.start();

				return false;
			}

			function assocComplete() {
				if (dlg != null) {
					dlg.close();
				}
			}

			function inProgressDialog() {
				if (dlg == null) {
					dlg = SP.UI.ModalDialog.showWaitScreenWithNoClose("associating workflow", "custom workflow association", null, null);
				}
			}

			// Get user info from people picker
			function getUserFromPeoplePicker() {
				var peoplePicker = SPClientPeoplePicker.SPClientPeoplePickerDict.peoplePickerDiv_TopSpan;
				if (peoplePicker) {
					var users = peoplePicker.GetAllUserInfo();
					if (users.length > 0) {
						return users[0];
					}
				}
				return null;
			}

			function populatePeoplePicker(peoplePickerId, userLoginName) {
				// Get the people picker instance
				var peoplePicker = SPClientPeoplePicker.SPClientPeoplePickerDict[peoplePickerId];

				if (peoplePicker) {
					// Clear existing users
					peoplePicker.DeleteProcessedUser();

					// Add the user by login name
					peoplePicker.AddUserKeys(userLoginName);
				}
			}

			function stringToDate(dateString) {
				// Prüfen ob der String das richtige Format hat
				if (!dateString || typeof dateString !== 'string') {
					throw new Error('Input muss ein String sein');
				}
				// String in Teile aufteilen
				const parts = dateString.split('.');
				if (parts.length !== 3) {
					throw new Error('Format muss dd.mm.yyyy sein');
				}
				const day = parseInt(parts[0], 10);
				const month = parseInt(parts[1], 10);
				const year = parseInt(parts[2], 10);
				// Validierung der Werte
				if (isNaN(day) || isNaN(month) || isNaN(year)) {
					throw new Error('Ungültige Datumswerte');
				}
				if (month < 1 || month > 12) {
					throw new Error('Monat muss zwischen 1 und 12 liegen');
				}
				if (day < 1 || day > 31) {
					throw new Error('Tag muss zwischen 1 und 31 liegen');
				}
				// Date-Objekt erstellen (Monat ist 0-basiert in JavaScript)
				const date = new Date(year, month - 1, day);
				// Prüfen ob das Datum gültig ist (z.B. 31.02. würde automatisch korrigiert)
				if (date.getDate() !== day || date.getMonth() !== month - 1 || date.getFullYear() !== year) {
					throw new Error('Ungültiges Datum');
				}
				return date;
			}
			// ---------- Save workflow association ----------
			function associateWF(state, pauseFunction) {
				if (complete != 0)
					return complete;

				var historyListId = "";
				var taskListId = "";
				var metadata = new Object();

				// Get form input values and set workflow in-argument values
				var strInputValue = document.getElementById("strInput").value;
				if (strInputValue) {
					metadata['strArg'] = strInputValue;
				}
				var intInputValue = document.getElementById("intInput").value;
				if (intInputValue) {
					var intValue = parseInt(intInputValue);
					if (intValue)
						metadata['intArg'] = intValue;
				}
				var dateTimeInputValue = document.getElementById("ctl00_PlaceHolderMain_dateTimeInput_dateTimeInputDate").value;
				if (dateTimeInputValue) {
					const dateTimeValue = stringToDate(dateTimeInputValue);
					if (dateTimeValue) {
						metadata['dateTimeArg'] = dateTimeValue.toISOString();
					}
				}

				// Get approver from people picker
				var approverInfo = getUserFromPeoplePicker();
				if (approverInfo) {
					metadata['ApproverLoginName'] = approverInfo.Key;
					metadata['ApproverDisplayName'] = approverInfo.DisplayText;
					metadata['ApproverEmail'] = approverInfo.EntityData.Email;
				}

				var context = SP.ClientContext.get_current();
				var web = context.get_web();
				var wfManager = SP.WorkflowServices.WorkflowServicesManager.newObject(context, web);

				var newHistoryList = null;
				var taskList = null;

				// Set history list id. If new list, create new first.
				if (historyListName) {
					if (historyListName[0] == 'z') {
						// Need to create new history list for the association
						historyListName = historyListName.substring(1); //remove the 'z'
						var listCreationInfo = new SP.ListCreationInformation();
						listCreationInfo.set_templateType(SP.ListTemplateType.workflowHistory);
						listCreationInfo.set_title(historyListName);
						listCreationInfo.set_description(historyListDescription);
						newHistoryList = web.get_lists().add(listCreationInfo);
						context.load(newHistoryList, 'Id');
					}
					else {
						// Get history list 
						historyListId = historyListName;
					}
				}

				// Set task list id. If new list, create new first. 
				if (taskListName) {
					if (taskListName[0] == 'z') {
						// Need to create new task list for the association
						taskListName = taskListName.substring(1);
						var listCreationInfo = new SP.ListCreationInformation();
						listCreationInfo.set_templateType(SP.ListTemplateType.tasksWithTimelineAndHierarchy);
						listCreationInfo.set_title(taskListName);
						listCreationInfo.set_description(taskListDescription);
						taskList = web.get_lists().add(listCreationInfo);
					}
					else {
						var listCollection = web.get_lists();
						taskList = listCollection.getById(taskListName);
					}
					context.load(taskList, 'Id');
					var contentTypeCollection = web.get_availableContentTypes();
					var contentType = contentTypeCollection.getById(CID_O15WorkflowTask);
					context.load(contentType, 'Name');
					var taskListContentTypeCollection = taskList.get_contentTypes();
					context.load(taskListContentTypeCollection, 'Include(Name)');
				}

				//  Check if task list contains the OOTB SharePoint 2013 Workflow Task content type

				context.executeQueryAsync(function (sender, args) {

					complete = 0.66;

					if (newHistoryList != null) {
						historyListId = newHistoryList.get_id().toString();
					}
					taskListId = taskList.get_id().toString();

					metadata["HistoryListId"] = historyListId;
					metadata["TaskListId"] = taskListId;

					var eventTypes = new Array();
					if (autoStartCreate) {
						eventTypes.push("ItemAdded");
					}
					if (autoStartChange) {
						eventTypes.push("ItemUpdated");
					}
					if (allowManual) {
						eventTypes.push("WorkflowStart");
					}

					// If workflow association exists, then we will update its subscription information. Otherwise, it's a new association, and we will add the new subscription.

					if (subscriptionId != null && subscriptionId != "") {
						// Updating an existing subscription
						var subscription = wfManager.getWorkflowSubscriptionService().getSubscription(subscriptionId);
						subscription.set_name(workflowName);
						subscription.set_eventTypes(eventTypes);
						for (var key in metadata) {
							subscription.setProperty(key, metadata[key]);
						}
						// Publish
						wfManager.getWorkflowSubscriptionService().publishSubscription(subscription);
						context.executeQueryAsync(
							function (sender, args) {
								// Success
								complete = 1;
								location.href = redirectUrl;
							},
							function (sender, args) {
								// Error occured
								complete = 1;
								alert(errorMessage + " " + args.get_message());
							}
						);
					}
					else {
						// Add new workflow association
						var newSubscription = SP.WorkflowServices.WorkflowSubscription.newObject(context);
						newSubscription.set_definitionId(definitionId);
						newSubscription.set_eventSourceId(eventSourceId);
						newSubscription.set_eventTypes(eventTypes);
						newSubscription.set_name(workflowName);
						for (var key in metadata) {
							newSubscription.setProperty(key, metadata[key]);
						}
						// Publish
						wfManager.getWorkflowSubscriptionService().publishSubscriptionForList(newSubscription, listId);

						context.executeQueryAsync(
							function (sender, args) {
								// Success
								complete = 1;
								location.href = redirectUrl;
							},
							function (sender, args) {
								// Error occured
								complete = 1;
								alert(errorMessage + " " + args.get_message());
							}
						);
					}
				},
					function (sender, args) {
						// Error occured
						complete = 1;
						alert(errorMessage + " " + args.get_message());
					})

				complete = 0.33;
				return complete;
			}

			function getExistingSubscriptionData() {
				// The subscription id is available on page load
				if (subscriptionId) {
					// Create workflow manager instance
					var context = SP.ClientContext.get_current();
					var wfManager = SP.WorkflowServices.WorkflowServicesManager.newObject(context, context.get_web());
					var subscriptionService = wfManager.getWorkflowSubscriptionService();
					var subscription = subscriptionService.getSubscription(subscriptionId);

					context.load(subscription);
					context.executeQueryAsync(
						function () {
							// Parse existing properties and populate form
							var existingProperties = subscription.get_propertyDefinitions();
							populateFormWithExistingData(existingProperties);
						},
						function (sender, args) {
							console.log('Error retrieving subscription: ' + args.get_message());
						}
					);
				}
			}

			function formatDate(date) {
				if (!(date instanceof Date) || isNaN(date)) {
					return null;
				}

				const day = date.getDate().toString().padStart(2, '0');
				const month = (date.getMonth() + 1).toString().padStart(2, '0');
				const year = date.getFullYear();

				return `${day}.${month}.${year}`;
			}

			function populateFormWithExistingData(properties) {
				// Example: populate your form controls with existing values
				if (properties['strArg']) {
					document.getElementById("strInput").value = properties['strArg'];
				}

				if (properties['intArg']) {
					document.getElementById("intInput").value = properties['intArg'];
				}

				if (properties['ApproverLoginName']) {
					populatePeoplePicker('peoplePickerDiv_TopSpan', properties['ApproverLoginName']);
				}

				if (properties['dateTimeArg']) {
					var dateTimeValue = new Date(properties['dateTimeArg']);
					document.getElementById("ctl00_PlaceHolderMain_dateTimeInput_dateTimeInputDate").value = formatDate(dateTimeValue);
				}
			}

			function setHeader() {
				var headerLabel = document.getElementById('wfHeader');
				if (headerLabel != null)
					headerLabel.innerText = headerString;
				getExistingSubscriptionData();
			}

			Sys.Application.add_load(setHeader);

			// Initialize people picker when page loads
			SP.SOD.executeFunc('sp.js', 'SP.ClientContext', function () {
				SP.SOD.executeFunc('clientpeoplepicker.js', 'SPClientPeoplePicker', initializePeoplePicker);
			});
    </script>
</div>
</asp:Content>