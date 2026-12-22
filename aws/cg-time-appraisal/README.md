# cg-time-appraisal — "Appraise timesheets" for CG Time

CG Time's **Payroll → Hours** tab has an **Appraise timesheets** button for a
Pay Group's payroll approvers. CG Time runs the checks itself (very long days,
back-to-back shifts, split shifts, missed clock-outs, public holidays worked,
long runs without a day off, staff with no days, big changes from the last
pay). This service then sends those findings — as text — to **Claude on Amazon
Bedrock** and returns a short written appraisal: what to look at first and what
to do about it.

It's the same design as the DPM Hub's "Review the batch": a small Lambda behind
an HTTP API, in the same AWS account, region **Asia Pacific (Sydney)
`ap-southeast-2`**, using the **Australia** inference profile for Claude
Sonnet 4.6 (`au.anthropic.claude-sonnet-4-6`), so the data stays in Australian
regions.

It is a separate stack from DPM's because CG HUBS is served from a different
address (`https://conceptgrouppng.github.io`) and signs in with a different app
registration (CG Time).

## What is sent, and what is kept

- **Sent to AWS:** the Pay Group code, the Pay Period dates, the overtime rule,
  totals, and each finding — Employee #, name, date, clock times and hours. No
  pay rates, pay, bank details or anything else.
- **Kept in AWS:** nothing. The logs (14 days) hold only the number of tokens
  used and any error message.
- **Kept in SharePoint:** each run is saved in the **CG_PayAppraisals** list on
  the CG_Time site (who ran it, when, the hours, the findings and Claude's
  appraisal). Anyone who can see Payroll → Hours can read the last one; only
  the Pay Group's payroll approvers can run it.
- **Who can call it:** only someone signed in to CG Time. The API checks the
  Microsoft sign-in token was issued by Concept Group's tenant to the CG Time
  app; anything else is refused before it reaches the Lambda.

**Cost:** about US$0.02–0.05 per appraisal (one Sonnet call, text only).

## One-time setup

Do this in **CloudShell** (the `>_` icon at the top of the AWS console, region
**Sydney**). Paste each command on its own and wait for it to finish.

1. **Check Claude answers in this account** (it should, as DPM already uses it):
   ```
   aws bedrock-runtime converse --model-id au.anthropic.claude-sonnet-4-6 --messages '[{"role":"user","content":[{"text":"hello"}]}]' --query 'output.message.content[0].text'
   ```
   It should reply with a greeting.
2. **Get the template:**
   ```
   curl -sO https://raw.githubusercontent.com/ConceptGroupPNG/CG_HUBS/main/aws/cg-time-appraisal/cg-time-appraisal.yaml
   ```
3. **Create the stack:**
   ```
   aws cloudformation deploy --stack-name cg-time-appraisal --template-file cg-time-appraisal.yaml --capabilities CAPABILITY_IAM
   ```
   Wait for *Successfully created/updated stack* (about a minute).
4. **Get its address:**
   ```
   aws cloudformation describe-stacks --stack-name cg-time-appraisal --query "Stacks[0].Outputs[?OutputKey=='AppraiseUrl'].OutputValue" --output text
   ```
   It prints something like `https://abc123.execute-api.ap-southeast-2.amazonaws.com/appraise`.
5. **Give it to Claude** (or put it in `shared/cg-config.js` as `appraisalApi`
   on the `time` entry). Until it's there, the button still runs the checks,
   without Claude's written appraisal.

Also run **setup/Setup-PayAppraisals.ps1** once, so appraisals are kept.

## If something goes wrong

| Message in CG Time | Fix |
| --- | --- |
| *didn't accept your sign-in* | The stack's **ClientId** must be CG Time's (`b8139965-…`, in `shared/cg-config.js`). In CloudFormation, **Update** → *Use current template* to correct it. |
| The button does nothing, and the browser console shows **CORS** | The **AllowedOrigin** parameter must be exactly `https://conceptgrouppng.github.io`, no slash at the end. |
| *Claude took too long to answer* | The API waits 30 seconds at most. Press **Appraise again**. |
| *AccessDeniedException … model* | Claude Sonnet isn't enabled in this account. Do step 1 and check Bedrock model access. |
| *isn't kept: the CG_PayAppraisals list isn't there yet* | Run `setup/Setup-PayAppraisals.ps1`. |

- **Error details:** CloudWatch → Log groups → `/aws/lambda/cg-time-appraisal`.
- **To switch off:** set `appraisalApi: ""` in `shared/cg-config.js`. To remove
  everything, delete the `cg-time-appraisal` stack.
