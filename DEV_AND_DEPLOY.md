# Running in Dev & Deploy Modes

Environment setup is managed by [setup-deploy-env.sh](setup-deploy-env.sh), which targets project `ct-kpi-automation` in region `us-central1`. Always **`source`** it so environment variables persist in your shell.

---

## Quick Reference

| Mode | Command | Auth Used |
| :--- | :--- | :--- |
| **Dev** | `source setup-deploy-env.sh dev` (or with custom email: `source setup-deploy-env.sh you@cityteam.org dev`) | User `gcloud` account (defaults to `gdejager@cityteam.org`), unsets `GOOGLE_APPLICATION_CREDENTIALS` |
| **Deploy** | `./deployment_run_file.sh` | Service account key `ct-kpi-automation-d56fab25ab61.json` (activates for `gcloud` and exports `GOOGLE_APPLICATION_CREDENTIALS`) |

---

## 1. Dev Mode (Local Development)

### Initialize environment
Make sure you have logged in once with `gcloud auth login`, then run:

```bash
source setup-deploy-env.sh dev
# Or specify another account (mode defaults to dev if omitted):
source setup-deploy-env.sh your-email@cityteam.org dev
```

This unsets `GOOGLE_APPLICATION_CREDENTIALS`, sets your `gcloud` account/project/region, and exports `PROJECT_ID`, `REGION`, `SA_KEY_PATH`, `SKIP_SCHEDULER`, and `COMPUTE_SVC_ACCOUNT`.

### Run tasks locally via CLI ([main.py](main.py))
```bash
python main.py --task all
python main.py --task renew
```

Valid `--task` values (default: `all`):
`renew`, `alum`, `util`, `impact`, `tp`, `atwork`, `marketing`, `ops`, `attendance`, `all`

### Run as a local HTTP Cloud Function
```bash
functions-framework --target=run_my_script
```
Pass the task via JSON body (`{"task": "renew"}`) or query parameter (`?task=renew`). Defaults to `all`.

> **Auth note:** In [auth_utils.py](auth_utils.py), Python loads `ct-kpi-automation-d56fab25ab61.json` (or `SERVICE_ACCOUNT_FILENAME`) directly if the file exists in the repo root, even in `dev` mode. It only falls back to Application Default Credentials (ADC) when that file is absent.

---

## 2. Deploy Mode (Cloud Function & Scheduler)

### Deploy the Cloud Function ([deployment_run_file.sh](deployment_run_file.sh))
Execute (do **not** `source`) the script:

```bash
./deployment_run_file.sh
```

What it does:
1. Saves your current `gcloud` account and restores it automatically on exit.
2. Sources `setup-deploy-env.sh deploy` using `ct-kpi-automation-d56fab25ab61.json`.
3. Attempts to bind `roles/run.invoker` to `$COMPUTE_SVC_ACCOUNT` (warns and continues if already set or lacking IAM admin permission).
4. Deploys Gen 2 HTTP Cloud Function `kpi-automation-job` (`python311`, `us-central1`, `1Gi` RAM, `900s` timeout, entry point `run_my_script`). Because `.gcloudignore` includes `.gitignore`, `*.json` keys are **not** uploaded—the deployed function authenticates with `$COMPUTE_SVC_ACCOUNT` via ADC.
5. Prints the service URL and status.

### Also create/update Cloud Scheduler ([deploy_scheduler.sh](deploy_scheduler.sh))
Scheduler updates are skipped by default (`SKIP_SCHEDULER=true`). To deploy and create/update the daily `6:00 AM America/Los_Angeles` job (`kpi-automation-job-trigger`, posting `{"task": "all"}` to `?task=all`):

```bash
SKIP_SCHEDULER=false ./deployment_run_file.sh
```

### Initialize deploy env manually (without deploying)
```bash
source setup-deploy-env.sh deploy
```

---

## 3. Cleanup ([cleanup_deployment.sh](cleanup_deployment.sh))

Deletes the `kpi-automation-job` Cloud Function and `kpi-automation-job-trigger` Scheduler job (sources `setup-deploy-env.sh` with default `dev` mode):

```bash
./cleanup_deployment.sh
```

---
To test the function before scheduling it:
> gcloud functions call kpi-automation-job     --region="us-central1"     --data='{"task": "all"}'
 (Note, if the entire run time is >300s (which is typically), the shell client throws a timeout error. This doesn’t affect the actual cloud run execution. The error can be ignored. Sadly 300s is fixed. )

 
