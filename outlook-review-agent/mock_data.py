"""
Mock Outlook mailbox data for testing the review agent.
Simulates a realistic inbox with a mix of urgent, action-needed,
informational, and low-priority emails.
"""

from datetime import datetime, timedelta

_now = datetime.now()

MOCK_EMAILS = [
    {
        "id": "email_001",
        "subject": "URGENT: Production API returning 500 errors",
        "from": "alerts@monitoring.company.com",
        "from_name": "Production Monitoring",
        "to": "subhas.patel@company.com",
        "date": (_now - timedelta(hours=1, minutes=15)).strftime("%Y-%m-%d %H:%M"),
        "is_read": False,
        "has_attachments": False,
        "importance": "high",
        "folder": "Inbox",
        "preview": "The payment processing API has been returning 500 errors for the last hour. 847 transactions affected.",
        "body": """Hi Team,

CRITICAL ALERT: The payment processing API (api.company.com/v2/payments) has been returning HTTP 500 errors for 72 minutes.

Impact:
- 847 failed payment transactions
- Estimated revenue loss: $12,400/hour
- 3 enterprise customers affected (Acme Corp, TechStart, GlobalPay)

Error logs show: "Database connection pool exhausted"

Action Required:
1. @DevOps: Check database connection limits immediately
2. @Backend Team: Review recent deployments (v2.3.1 was deployed at 14:30 today)
3. @Customer Success: Notify affected enterprise customers

Status page has been updated. Please join the incident bridge: https://meet.company.com/incident-123

- Production Monitoring System""",
    },
    {
        "id": "email_002",
        "subject": "Performance Review Submission Deadline: TOMORROW",
        "from": "hr@company.com",
        "from_name": "HR Department",
        "to": "subhas.patel@company.com",
        "date": (_now - timedelta(hours=3)).strftime("%Y-%m-%d %H:%M"),
        "is_read": False,
        "has_attachments": True,
        "importance": "high",
        "folder": "Inbox",
        "preview": "Reminder: Your Q4 self-assessment must be submitted by 5:00 PM tomorrow.",
        "body": f"""Dear Subhas,

This is a final reminder that your Q4 performance self-assessment is due by 5:00 PM TOMORROW, {(_now + timedelta(days=1)).strftime("%B %d, %Y")}.

Submission portal: https://hr.company.com/reviews/2024-q4

What you need to complete:
1. Self-assessment questionnaire (~15 minutes)
2. Goal achievement summary (list your top 3 accomplishments)
3. Development goals for next quarter

Non-submission will result in your manager completing the review without your input.

If you have any issues with the portal, contact hr-support@company.com.

Best regards,
HR Department""",
    },
    {
        "id": "email_003",
        "subject": "Invoice #INV-2024-0892 - Payment Due in 3 Days",
        "from": "billing@cloudservices.io",
        "from_name": "CloudServices Billing",
        "to": "subhas.patel@company.com",
        "date": (_now - timedelta(hours=6)).strftime("%Y-%m-%d %H:%M"),
        "is_read": False,
        "has_attachments": True,
        "importance": "normal",
        "folder": "Inbox",
        "preview": "Your invoice for cloud infrastructure services is due in 3 days. Amount: $4,850.00",
        "body": f"""Dear Subhas Patel,

Your invoice for cloud infrastructure services is ready.

Invoice Details:
- Invoice #: INV-2024-0892
- Amount Due: $4,850.00
- Due Date: {(_now + timedelta(days=3)).strftime("%B %d, %Y")}
- Services: AWS EC2, S3 Storage, CloudFront CDN (November 2024)

Payment Methods:
- Online: https://billing.cloudservices.io/pay/INV-2024-0892
- Bank Transfer: Account details in attached PDF
- Credit Card: Call 1-800-CLOUD-42

A $50 late fee will apply if payment is not received by the due date.

Please contact accounts@cloudservices.io with any queries.

Thank you for your business,
CloudServices Billing Team""",
    },
    {
        "id": "email_004",
        "subject": "Re: Code review request - authentication module refactor",
        "from": "priya.sharma@company.com",
        "from_name": "Priya Sharma",
        "to": "subhas.patel@company.com",
        "date": (_now - timedelta(hours=8)).strftime("%Y-%m-%d %H:%M"),
        "is_read": False,
        "has_attachments": False,
        "importance": "normal",
        "folder": "Inbox",
        "preview": "Hi Subhas, I've completed the auth module refactor. Can you review the PR before our team meeting on Thursday?",
        "body": """Hi Subhas,

I've completed the authentication module refactor we discussed last week. The PR is ready for your review.

PR Link: https://github.com/company/backend/pull/456
Branch: feature/auth-refactor
Changes: ~450 lines modified across 12 files

Key changes:
- Migrated from JWT to session-based auth for the admin panel
- Added rate limiting on login endpoints (10 attempts/minute)
- Implemented refresh token rotation
- Added audit logging for all auth events

I need your review before our team meeting on Thursday so we can merge it this sprint. It would be great if you could review it by end of day Wednesday.

Let me know if you have questions!

Thanks,
Priya""",
    },
    {
        "id": "email_005",
        "subject": "Meeting Invitation: Q1 2025 Planning Session",
        "from": "sarah.chen@company.com",
        "from_name": "Sarah Chen (Engineering Manager)",
        "to": "subhas.patel@company.com",
        "date": (_now - timedelta(days=1)).strftime("%Y-%m-%d %H:%M"),
        "is_read": True,
        "has_attachments": True,
        "importance": "normal",
        "folder": "Inbox",
        "preview": "You're invited to the Q1 2025 planning session. Please confirm attendance and review the pre-read materials.",
        "body": f"""Hi Subhas,

You're invited to the Q1 2025 Engineering Planning Session.

Date: {(_now + timedelta(days=5)).strftime("%A, %B %d, %Y")}
Time: 2:00 PM - 5:00 PM EST
Location: Conference Room A / Teams: https://teams.microsoft.com/meeting/q1-planning

Agenda:
1. Q4 2024 retrospective (30 mins)
2. Q1 2025 roadmap overview (45 mins)
3. Team capacity planning (30 mins)
4. OKR alignment (45 mins)
5. Q&A and open discussion (30 mins)

Please:
- Confirm your attendance by replying to this email
- Review the pre-read document (attached): Q1-2025-Planning-PreRead.pdf
- Come prepared with your team's top 3 priorities for Q1

RSVP by {(_now + timedelta(days=2)).strftime("%B %d")}. If you cannot attend, please let me know so we can arrange a separate briefing.

Best,
Sarah Chen
Engineering Manager""",
    },
    {
        "id": "email_006",
        "subject": "Project Phoenix - Status Update & Blocker Needs Your Approval",
        "from": "david.kim@company.com",
        "from_name": "David Kim",
        "to": "subhas.patel@company.com",
        "date": (_now - timedelta(days=1, hours=4)).strftime("%Y-%m-%d %H:%M"),
        "is_read": True,
        "has_attachments": False,
        "importance": "normal",
        "folder": "Inbox",
        "preview": "Project Phoenix is 2 weeks behind schedule. We're blocked on your approval of the data migration script.",
        "body": """Hi Subhas,

Quick update on Project Phoenix:

Current Status: At Risk - 2 weeks behind schedule

Completed:
- Frontend redesign (100%)
- API integration (90% - minor bugs remain)
- QA testing phase 1 (complete)

Blocked:
- Data migration script needs YOUR APPROVAL before we can proceed
  - Script is ready and tested in staging
  - Estimated migration time: 4 hours (planned for next maintenance window)
  - Without approval this week, we miss the Jan 15 launch date

Action Needed from You:
1. Review and approve the data migration script: https://docs.company.com/phoenix/migration-v2
2. Confirm the maintenance window (I've proposed Jan 11, 2:00 AM EST)

Can we schedule a quick 15-minute call this week to unblock this?

Thanks,
David""",
    },
    {
        "id": "email_007",
        "subject": "Updated Remote Work Policy - Acknowledgment Required by Dec 20",
        "from": "hr@company.com",
        "from_name": "HR Department",
        "to": "subhas.patel@company.com",
        "date": (_now - timedelta(days=4)).strftime("%Y-%m-%d %H:%M"),
        "is_read": False,
        "has_attachments": True,
        "importance": "normal",
        "folder": "Inbox",
        "preview": "New remote work policy effective January 1, 2025. Please read and acknowledge by December 20.",
        "body": """Dear Subhas,

We have updated our Remote Work Policy effective January 1, 2025.
Please read and acknowledge by December 20, 2024.

Key Changes:
1. Office Attendance: Minimum 2 days/week (previously 1 day/week)
2. Core Hours: 10 AM - 3 PM local time (all team members online)
3. Home Office Equipment: Company will provide up to $500 for home office setup
4. Internet Allowance: $50/month reimbursement

Action Required:
1. Read the full policy (attached: Remote-Work-Policy-2025.pdf)
2. Complete acknowledgment form: https://hr.company.com/policy-ack/remote-work-2025
3. Deadline: December 20, 2024

If the new policy creates challenges for you, please speak with your manager before the deadline.

HR Department""",
    },
    {
        "id": "email_008",
        "subject": "TechDigest Weekly Newsletter - Issue #247",
        "from": "newsletter@techdigest.com",
        "from_name": "TechDigest Weekly",
        "to": "subhas.patel@company.com",
        "date": (_now - timedelta(days=2)).strftime("%Y-%m-%d %H:%M"),
        "is_read": False,
        "has_attachments": False,
        "importance": "low",
        "folder": "Inbox",
        "preview": "This week: AI developments, cloud cost optimization tips, and the top 10 GitHub repos of the week.",
        "body": """TechDigest Weekly - Issue #247

AI & ML
- OpenAI releases GPT-5 preview to select developers
- Google DeepMind's AlphaCode 2 outperforms 85% of competitive programmers

Cloud & Infrastructure
- AWS re:Invent 2024: 47 new service announcements
- How to cut cloud costs by 40% with reserved instances

Development
- Top 10 GitHub repos this week
- Rust 2024 edition: What's new

Security
- Critical vulnerability in popular npm package (affects 2M projects)
- Zero-trust architecture: A practical guide

Unsubscribe: https://techdigest.com/unsubscribe""",
    },
    {
        "id": "email_009",
        "subject": "Your AWS bill for November 2024 is 23% higher than last month",
        "from": "billing@aws.amazon.com",
        "from_name": "Amazon Web Services",
        "to": "subhas.patel@company.com",
        "date": (_now - timedelta(days=3)).strftime("%Y-%m-%d %H:%M"),
        "is_read": True,
        "has_attachments": False,
        "importance": "normal",
        "folder": "Inbox",
        "preview": "Your AWS bill for November 2024: $11,247.83. This is 23% higher than last month ($9,143.21).",
        "body": """Hello,

Your AWS bill for November 2024 is now available.

Account: 123456789012
Billing Period: November 1-30, 2024
Total Amount: $11,247.83
Change: +23% vs October 2024 ($9,143.21)

Top Services by Cost:
1. Amazon EC2: $5,234.10 (46.5%)
2. Amazon RDS: $2,891.44 (25.7%)
3. Amazon S3: $1,456.22 (12.9%)
4. Amazon CloudFront: $892.15 (7.9%)
5. Other services: $773.92 (6.9%)

The notable increase in EC2 costs may warrant a review of running instances for optimization opportunities.

Payment will be auto-charged to your credit card on file on December 15, 2024.

Amazon Web Services""",
    },
    {
        "id": "email_010",
        "subject": "FLASH SALE - 50% OFF Everything This Weekend Only! ????",
        "from": "deals@shopnow-promo.biz",
        "from_name": "ShopNow Deals",
        "to": "subhas.patel@company.com",
        "date": (_now - timedelta(days=2, hours=6)).strftime("%Y-%m-%d %H:%M"),
        "is_read": False,
        "has_attachments": False,
        "importance": "low",
        "folder": "Inbox",
        "preview": "HUGE savings this holiday season! Limited time offer - don't miss out!",
        "body": """HOLIDAY MEGA SALE - 50% OFF EVERYTHING!

Don't miss out on our biggest sale of the year!

SHOP NOW: https://shopnow-promo.biz/sale

Limited time only! Sale ends midnight Sunday.

[Unsubscribe] | [View in browser]""",
    },
]

MOCK_FOLDERS = [
    {"name": "Inbox", "unread_count": 7, "total_count": 10},
    {"name": "Sent Items", "unread_count": 0, "total_count": 45},
    {"name": "Drafts", "unread_count": 0, "total_count": 2},
    {"name": "Deleted Items", "unread_count": 0, "total_count": 18},
    {"name": "Junk Email", "unread_count": 3, "total_count": 12},
]
