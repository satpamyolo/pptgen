# ⛪ Catholic Liturgy PowerPoint Generator (`pptgen`)

An automated, serverless document-to-PowerPoint converter for Catholic Sunday Liturgy presentations (Indonesian and Javanese). Integrated with a **Telegram Bot** and deployed as a **Serverless Docker Container on AWS Lambda** with a fully automated **GitHub Actions CI/CD pipeline**.

---

## 📌 Architecture Overview

```text
┌────────────────────────────────────────────────────────────────────────────────────────┐
│                              END-TO-END SYSTEM FLOW                                    │
│                                                                                        │
│   1. USER INTERACTION                    2. INGRESS & SERVERLESS RUNNER                │
│  ┌────────────────────────┐             ┌───────────────────────────────────────────┐  │
│  │ Telegram App (User)    │             │ Telegram Webhook Gateway                  │  │
│  │ Sends .doc / .docx     │ ──HTTPS───▶ │ (api.telegram.org)                        │  │
│  └────────────────────────┘             └─────────────────────┬─────────────────────┘  │
│                                                               │                        │
│                                                               ▼ HTTPS POST             │
│                                         ┌───────────────────────────────────────────┐  │
│                                         │ AWS Lambda Function URL (Public Endpoint) │  │
│                                         └─────────────────────┬─────────────────────┘  │
│                                                               │                        │
│                                                               ▼                        │
│   3. CONTAINER RUNTIME (Docker on AWS Lambda)                                         │
│  ┌──────────────────────────────────────────────────────────────────────────────────┐  │
│  │ Ephemeral /tmp Execution:                                                        │  │
│  │  1. Download .doc/.docx attachment via Telegram getFile API                      │  │
│  │  2. Headless LibreOffice: Convert binary .doc -> XML .docx                       │  │
│  │  3. doctoppt.py:                                                                 │  │
│  │     • Language Detection (Indonesian vs. Javanese)                               │  │
│  │     • Date & Liturgical Year Calculation (Sunday + Saturday 17.00 WIB)          │  │
│  │     • Cover Slides (1920x1080 16:9 baked background templates)                   │  │
│  │     • Widescreen ARDAS IX KAS slides (20.0" x 11.25")                            │  │
│  │     • Section Transition Cards (Tanda Salib, Homili, Kudus, Komuni)              │  │
│  │     • 2-Slide Doa Umat Intention Standard (Gold headers + congregation response) │  │
│  │     • Content slides with balanced 2-3 line chunking on dark purple (#1A1424)    │  │
│  │  4. Send generated .pptx directly back to Telegram chat via sendDocument         │  │
│  │  5. Ephemeral disk cleanup (os.remove)                                            │  │
│  └──────────────────────────────────────────────────────────────────────────────────┘  │
│                                                                                        │
│   4. OBSERVABILITY & METRICS                                                           │
│  ┌──────────────────────────────────────────────────────────────────────────────────┐  │
│  │ Amazon CloudWatch Logs (/aws/lambda/pptgenerator)                                │  │
│  │ Execution duration (~3s), memory usage (~320 MB), error tracking                 │  │
│  └──────────────────────────────────────────────────────────────────────────────────┘  │
└────────────────────────────────────────────────────────────────────────────────────────┘
```

---

## ✨ Features

- **Bilingual Support:** Automatically detects Indonesian (`HARI MINGGU BIASA`) or Javanese (`NGAHAD LUMRAH`).
- **High-Quality Cover Slides:** Pre-rendered 1080p graphics with automatic in-place dynamic text replacement for:
  - Sunday Mass (08.00 WIB & 05.30 WIB)
  - Saturday Anticipation Mass (17.00 WIB - automatically calculates previous day's date)
  - Mass Title & Liturgical Year (*e.g., TAHUN LITURGI C*)
- **Widescreen ARDAS Slides:** Fullscreen 20.0" $\times$ 11.25" slides with large, readable prayer text.
- **Section Transition Cards:** Full card template backgrounds for major liturgy milestones.
- **Standardized Doa Umat:** 2-slide pattern per prayer intention with Gold speaker roles (`Imam:`, `Lektor:`, `Umat:`), reader prompts (`Marilah kita mohon…` / `Kawula nyuwun…`), and dynamic congregation responses.
- **High Contrast & Typography:** Deep dark backgrounds (`#1A1424`) with bold white text (`#FFFFFF`) and warm gold headings (`#E6B800`) engineered for church projectors.
- **Zero Cost & Ephemeral Security:** Operates 100% within the permanent AWS Free Tier. Temporary files in `/tmp` are wiped immediately after delivery.

---

## 📂 Project Structure

```text
pptgen/
├── .github/
│   └── workflows/
│       └── deploy.yml          # GitHub Actions CI/CD automated pipeline
├── .gitignore                  # Git ignore rules (whitelists required template .pptx)
├── Dockerfile                  # Container definition (Python 3.11 + LibreOffice)
├── requirements.txt            # Python dependencies (python-docx, python-pptx, Pillow, boto3)
├── lambda_function.py          # AWS Lambda handler & Telegram Webhook controller
├── doctoppt.py                 # Core liturgy parser & presentation generator
├── cover/                      # Master 16:9 cover templates
│   ├── indo.pptx               # 6-slide Indonesian cover deck
│   └── java.pptx               # 3-slide Javanese cover deck
├── rd/
│   └── ardas/                  # ARDAS IX KAS widescreen prayer templates
│       ├── indo.pptx
│       └── java.pptx
└── template/
    └── template.pptx           # Single-slide section transition card template
```

---

## 🚀 How to Use

### 1. Via Telegram Bot (Primary Interface)
1. Open your bot in Telegram (search for your bot username).
2. Send `/start` or `/help` to view instructions.
3. Click the **attachment/paperclip icon** $\rightarrow$ select **File/Document** $\rightarrow$ upload your Word file (`.doc` or `.docx`).
4. The bot will reply with your finished presentation (`.pptx`) within 3–5 seconds.

### 2. Via Local CLI (Development / Testing)
```bash
# Convert an Indonesian document
python3 doctoppt.py "HARI MINGGU BIASA XXVI.doc" Output_Indonesia.pptx

# Convert a Javanese document
python3 doctoppt.py "NGAHAD LUMRAH XXVI.doc" Output_Jawa.pptx
```

---

## 🔄 Automated CI/CD Pipeline (GitHub Actions)

Deployments are 100% automated. When you push changes to the `main` branch, GitHub Actions builds and deploys the new container image to AWS Lambda.

```text
git push origin main ──▶ GitHub Actions ──▶ Docker Buildx ──▶ Amazon ECR ──▶ AWS Lambda Update
```

### GitHub Secrets Required

Configure the following secrets in **GitHub Repository $\rightarrow$ Settings $\rightarrow$ Secrets and variables $\rightarrow$ Actions**:

| Secret Name | Description | Example Value |
| :--- | :--- | :--- |
| `AWS_ACCESS_KEY_ID` | AWS IAM Access Key ID | `AKIAIOSFODNN7EXAMPLE` |
| `AWS_SECRET_ACCESS_KEY` | AWS IAM Secret Access Key | `wJalrXUtnFEMI/K7MDENG/...` |
| `AWS_REGION` | AWS Deployment Region | `ap-southeast-2` |
| `ECR_REPOSITORY` | Amazon ECR Repository Name | `pptgenerator` |
| `LAMBDA_FUNCTION_NAME` | AWS Lambda Function Name | `pptgenerator` |

### Everyday Development Workflow

```bash
# 1. Edit code or update slide templates locally
# 2. Stage and commit
git add .
git commit -m "Update cover layout and Doa Umat styling"

# 3. Push to GitHub
git push origin main
```
*GitHub Actions will automatically build the container and deploy it to AWS Lambda within ~60 seconds.*

---

## 🛠 Manual Deployment & Local Docker Build (Reference)

If you ever need to manually build or debug the container locally:

### 1. Build the Docker Image
> **Important for Mac Users:** Use `--platform linux/amd64` and `--provenance=false` for AWS Lambda compatibility.

```bash
docker build --platform linux/amd64 --provenance=false -t pptgenerator:latest .
```

### 2. Authenticate & Push to Amazon ECR
```bash
# Log in to ECR
aws ecr get-login-password --region ap-southeast-2 --profile pptgenerator | docker login --username AWS --password-stdin <ACCOUNT_ID>.dkr.ecr.ap-southeast-2.amazonaws.com

# Tag and push
docker tag pptgenerator:latest <ACCOUNT_ID>.dkr.ecr.ap-southeast-2.amazonaws.com/pptgenerator:latest
docker push <ACCOUNT_ID>.dkr.ecr.ap-southeast-2.amazonaws.com/pptgenerator:latest
```

### 3. Deploy to AWS Lambda
```bash
aws lambda update-function-code \
  --function-name pptgenerator \
  --image-uri <ACCOUNT_ID>.dkr.ecr.ap-southeast-2.amazonaws.com/pptgenerator:latest \
  --region ap-southeast-2 \
  --profile pptgenerator
```

### 4. Configure Lambda Environment Variables
Set your Telegram Bot API Token:
```bash
aws lambda update-function-configuration \
  --function-name pptgenerator \
  --environment "Variables={TELEGRAM_BOT_TOKEN=<YOUR_BOT_TOKEN>}" \
  --timeout 60 \
  --memory-size 1024 \
  --region ap-southeast-2 \
  --profile pptgenerator
```

### 5. Register Webhook with Telegram
```bash
# Retrieve public Function URL
URL=$(aws lambda get-function-url-config --function-name pptgenerator --region ap-southeast-2 --profile pptgenerator --query 'FunctionUrl' --output text)

# Set Webhook
curl -X POST "https://api.telegram.org/bot<YOUR_BOT_TOKEN>/setWebhook" \
     -H "Content-Type: application/json" \
     -d "{\"url\": \"$URL\"}"
```

---

## 📊 Monitoring & Observability

### Stream Live Logs via Terminal
```bash
aws logs tail /aws/lambda/pptgenerator --region ap-southeast-2 --profile pptgenerator --follow
```

### AWS CloudWatch Console
- **Metrics Dashboard:** View request counts, duration graphs, and error rates in the **AWS Lambda Console $\rightarrow$ Monitor**.
- **Application Logs:** Full Python stack traces and execution details are stored in CloudWatch Log Group `/aws/lambda/pptgenerator`.

---

## 💡 Cost Breakdown

| Component | Usage Profile | Monthly Cost |
| :--- | :--- | :--- |
| **AWS Lambda** | $\le 1,000,000$ requests & $400,000$ GB-seconds / month | **$\$0.00$** *(AWS Free Tier)* |
| **Amazon ECR** | Container Image storage ($\approx 700\text{ MB}$) | $\approx \mathbf{\$0.07}$ / month |
| **Telegram Bot API** | Webhook & File Transfers | **$\$0.00$** *(Free)* |
| **Total Estimated Cost** | Active Parish / Production Use | **$\approx \$0.07$ / month** *(Under 10 cents)* |
