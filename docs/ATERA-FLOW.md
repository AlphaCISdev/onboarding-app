# Create the Atera customer automatically (Power Automate)

When someone clicks **+ New client** in the onboarding app, the app saves a request in the SharePoint list
`OnboardingInstances` with **AteraCustomerId = `pending_atera`**. This flow picks that up within about a minute,
checks Atera for a duplicate, creates the customer, and writes the new Atera ID back. The app then shows
**Ready (Atera #id)** by itself.

The Atera API key lives only inside the flow (hidden with Secure inputs). It is never in the web page.

**You need:** a Power Automate **Premium** license (the HTTP action is Premium), your Atera API key
(Atera > Admin > API), and edit rights on the SharePoint site `alphacis.sharepoint.com`.
**Time:** about 20 minutes, once.

The flow follows the same rules as Grokbot's script (`bot/botctl.py process-customer-requests`):
- It only handles requests made by an **@alphacis.com** account.
- Same name (ignoring case, punctuation and Inc/LLC/Ltd/Corp/Co/PC/PLLC/The) **or** same domain counts as a duplicate. A duplicate creates nothing and shows **Duplicate (needs review)** in the app.
- It creates the customer with the name and (if given) the domain only. No contact, address, ZIP or phone.
- If anything fails, the app shows **Atera error (see notes)** with the reason. Nothing is ever deleted.

---

## 1. Create the flow and its trigger

1. Go to **make.powerautomate.com** > **+ Create** > **Automated cloud flow**.
2. Name: `Onboarding - create Atera customer`. Trigger: search **SharePoint** and pick **When an item is created or modified**. Click **Create**.
3. In the trigger:
   - **Site Address:** `https://alphacis.sharepoint.com`
   - **List Name:** `OnboardingInstances`
4. Open the trigger's **Settings** > **Trigger conditions** > **+ Add**, and add these two, one per box:
   ```
   @equals(triggerOutputs()?['body/AteraCustomerId'], 'pending_atera')
   ```
   ```
   @and(not(equals(triggerOutputs()?['body/Archived'], true)), endsWith(toLower(coalesce(triggerOutputs()?['body/Author/Email'], '')), '@alphacis.com'))
   ```
   The flow now only runs for new-client requests, and not for anything else that changes in the list.

> If the flow never starts, the column may have a different internal name on your site. In the trigger, open
> **Dynamic content**, hover **AteraCustomerId** and use the name it shows in place of `AteraCustomerId` above.

## 2. Variables

Add three **Initialize variable** actions (search "Initialize variable"):

| Name | Type | Value |
|---|---|---|
| `page` | Integer | `1` |
| `customers` | Array | `[]` |
| `notes` | String | expression: `coalesce(triggerOutputs()?['body/Notes'], '')` |

## 3. A Scope called **Try**

Add a **Scope** action and rename it `Try`. Put steps 3a to 3g inside it.

### 3a. Read all Atera customers (for the duplicate check)

1. Inside **Try**, add **Do until**. Rename it `Read customers`.
2. Inside it, add **HTTP** (Premium). Rename it `Get customers`:
   - **Method:** GET
   - **URI:** `https://app.atera.com/api/v3/customers?itemsInPage=50&page=@{variables('page')}`
   - **Headers:** `X-API-KEY` = *your Atera API key*, and `Accept` = `application/json`
   - **Settings** of this action: turn on **Secure inputs** and **Secure outputs**.
3. Add **Compose**, rename it `Merge`, input (expression): `union(variables('customers'), body('Get_customers')?['items'])`
4. Add **Set variable** `customers` = (expression) `outputs('Merge')`
5. Add **Increment variable** `page` by `1`.
6. Back on the **Do until** loop, set the condition (advanced mode / expression):
   ```
   @greater(variables('page'), body('Get_customers')?['totalPages'])
   ```

### 3b. Clean up the requested name and domain

Add **Compose**, rename `New name`, input (expression, one line):
```
trim(replace(replace(replace(replace(replace(replace(replace(replace(replace(replace(replace(replace(concat(' ', replace(replace(replace(replace(replace(replace(replace(replace(replace(toLower(triggerOutputs()?['body/Title']), '.', ' '), ',', ' '), '&', ' '), '''', ' '), '-', ' '), '(', ' '), ')', ' '), '/', ' '), '  ', ' '), ' '), ' inc ', ' '), ' llc ', ' '), ' ltd ', ' '), ' llp ', ' '), ' corp ', ' '), ' corporation ', ' '), ' co ', ' '), ' company ', ' '), ' pc ', ' '), ' pllc ', ' '), ' the ', ' '), '  ', ' '))
```

Add **Compose**, rename `Domain`, input (expression). It reads the `Domain:` line the app writes in the notes:
```
if(contains(variables('notes'), 'Domain: '), toLower(trim(first(split(last(split(variables('notes'), 'Domain: ')), decodeUriComponent('%0A'))))), '')
```

### 3c. Find duplicates

Add **Filter array**, rename `Duplicates`:
- **From:** `variables('customers')`
- Click **Edit in advanced mode** and paste:
```
@or(equals(trim(replace(replace(replace(replace(replace(replace(replace(replace(replace(replace(replace(replace(concat(' ', replace(replace(replace(replace(replace(replace(replace(replace(replace(toLower(coalesce(item()?['CustomerName'], '')), '.', ' '), ',', ' '), '&', ' '), '''', ' '), '-', ' '), '(', ' '), ')', ' '), '/', ' '), '  ', ' '), ' '), ' inc ', ' '), ' llc ', ' '), ' ltd ', ' '), ' llp ', ' '), ' corp ', ' '), ' corporation ', ' '), ' co ', ' '), ' company ', ' '), ' pc ', ' '), ' pllc ', ' '), ' the ', ' '), '  ', ' ')), outputs('New_name')), and(not(empty(outputs('Domain'))), equals(toLower(trim(coalesce(item()?['Domain'], ''))), outputs('Domain'))))
```

Add **Select**, rename `Match list`, From `body('Duplicates')`, switch to text mode and map to:
`concat('#', item()?['CustomerID'], ' ', item()?['CustomerName'])`

### 3d. Condition: is there a duplicate?

Add **Condition**: `length(body('Duplicates'))` **is greater than** `0`.

**If yes** (duplicate): add SharePoint **Update item**:
- Site Address / List Name: as in step 1. **Id:** `ID` from the trigger.
- **Title:** `Title` from the trigger (required field; unchanged)
- **AteraCustomerId:** `needs_review`
- **UpdatedByName:** `Atera flow` · **UpdatedAtIso:** expression `utcNow()`
- **Notes:** expression
```
concat(variables('notes'), decodeUriComponent('%0A%0A'), '[', formatDateTime(utcNow(), 'yyyy-MM-ddTHH:mm:ss.fffZ'), ' Atera flow] Duplicate in Atera, so nothing was created or changed. Possible match: ', join(body('Match_list'), '; '), '. If it is the same customer, enter its Atera ID in the app; otherwise archive this client.')
```

**If no**: add the steps 3e to 3g in the **No** branch.

### 3e. Create the customer in Atera

**HTTP**, rename `Create customer`:
- **Method:** POST · **URI:** `https://app.atera.com/api/v3/customers`
- **Headers:** `X-API-KEY` = *your key*, `Content-Type` = `application/json`
- **Body** (expression):
```
if(empty(outputs('Domain')), setProperty(json('{}'), 'CustomerName', triggerOutputs()?['body/Title']), setProperty(setProperty(json('{}'), 'CustomerName', triggerOutputs()?['body/Title']), 'Domain', outputs('Domain')))
```
- **Settings:** turn on **Secure inputs**.

Add **Compose**, rename `New ID`, input (expression):
`coalesce(body('Create_customer')?['ID'], body('Create_customer')?['CustomerID'], '')`

### 3f. Write the result back

SharePoint **Update item** (same Site, List, **Id** and **Title** as before):
- **AteraCustomerId:** expression `if(empty(string(outputs('New_ID'))), 'needs_review', string(outputs('New_ID')))`
- **UpdatedByName:** `Atera flow` · **UpdatedAtIso:** `utcNow()`
- **Notes:** expression
```
concat(variables('notes'), decodeUriComponent('%0A%0A'), '[', formatDateTime(utcNow(), 'yyyy-MM-ddTHH:mm:ss.fffZ'), ' Atera flow] ', if(empty(string(outputs('New_ID'))), 'Atera accepted the create call but did not return the new ID. Check Atera for the customer, then enter its ID in the app.', concat('Atera customer created: #', string(outputs('New_ID')), ' ', triggerOutputs()?['body/Title'], if(empty(outputs('Domain')), '', concat(' (domain ', outputs('Domain'), ')')), '. Requested by ', triggerOutputs()?['body/Author/Email'], '. No contact, address, ZIP or phone was entered.')))
```

### 3g. Log it on the client's Activity (optional)

SharePoint **Create item**, List `OnboardingEvents`:
- **Title:** expression `concat('Atera request: created Atera #', string(outputs('New_ID')))`
- **OnbInstanceId:** `OnbInstanceId` from the trigger · **Who:** `Atera flow` · **TsIso:** `utcNow()`

## 4. A Scope called **Catch** (if anything fails)

1. Below **Try** (not inside it), add a **Scope**, rename `Catch`.
2. On **Catch**, open **... > Configure run after** and tick only **has failed** and **has timed out** for `Try`.
3. Inside **Catch**, add SharePoint **Update item** (same Site, List, Id, Title):
   - **AteraCustomerId:** `atera_error`
   - **Notes:** expression
```
concat(variables('notes'), decodeUriComponent('%0A%0A'), '[', formatDateTime(utcNow(), 'yyyy-MM-ddTHH:mm:ss.fffZ'), ' Atera flow] The Atera customer was not created because a step failed. Open the flow run history in Power Automate for the reason. Nothing was deleted.')
```

**Save** the flow.

## 5. Test it

1. In the onboarding app, click **+ New client**, enter a test name such as `ZZ Test Client`, and click **Create client**.
2. Within about a minute the page shows **Ready (Atera #…)**. Check the customer in Atera.
3. Create `ZZ Test Client` again under a slightly different spelling (`ZZ Test Client, LLC`): it must show **Duplicate (needs review)** and create nothing.
4. Delete the test customer in Atera by hand and archive both test clients in the app.

A client that was already waiting before the flow existed: open it in the app and add an onboarding note. That counts
as a change, so the flow picks it up.

## 6. Turn off Grokbot's copy of this job

Grokbot's runner (`python3 bot/botctl.py process-customer-requests`) does the same job every 30 minutes. Once the
flow works, remove that command from Grokbot's schedule, so the two never create the same customer at the same time.
Everything else Grokbot does is unchanged.
