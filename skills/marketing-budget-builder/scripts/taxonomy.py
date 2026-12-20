"""Channel, placement and KPI vocabulary for the marketing budget and forecast toolkit.

Edit this file to change the dropdown lists in the workbook.
Stage codes: A = Awareness, C = Consideration, V = Conversion, R = Retention, D = Advocacy.
"""

STAGES = ["Awareness", "Consideration", "Conversion", "Retention", "Advocacy"]
STAGE_CODE = {"A": "Awareness", "C": "Consideration", "V": "Conversion", "R": "Retention", "D": "Advocacy"}

STAGE_INFO = {
    "Awareness": {
        "job": "Make the right people know the brand exists and what it stands for.",
        "question": "Who are you, and why should I care?",
        "kpis": "Reach, share of voice, aided awareness, branded search volume, video views, cost per thousand (CPM)",
        "tools": "Brand tracking study, social listening, ad verification, creative and video tools",
        "low": 0.25, "high": 0.40,
    },
    "Consideration": {
        "job": "Turn attention into interest: visits, sign-ups, enquiries, trials.",
        "question": "Is this right for me, and can I trust it?",
        "kpis": "Engaged sessions, leads, cost per lead, qualified leads, app installs, content downloads",
        "tools": "Web and app analytics, SEO and AI-visibility tools, marketing automation, webinar platform",
        "low": 0.20, "high": 0.30,
    },
    "Conversion": {
        "job": "Turn leads into paying customers at a cost the business can afford.",
        "question": "Why buy now, and why from you?",
        "kpis": "New customers, lead to customer rate, blended CAC, win rate, average order value, ROAS",
        "tools": "Mobile measurement partner and attribution, CRM, landing page and testing tools, call tracking",
        "low": 0.25, "high": 0.40,
    },
    "Retention": {
        "job": "Keep customers, renew them and grow what they spend.",
        "question": "Was this worth it, and should I stay?",
        "kpis": "Retention or renewal rate, churn, repeat purchase rate, lifetime value, revenue from existing customers",
        "tools": "CRM, email, WhatsApp and push automation, customer data platform, loyalty platform",
        "low": 0.05, "high": 0.15,
    },
    "Advocacy": {
        "job": "Turn happy customers into referrals, reviews and proof.",
        "question": "Would I recommend this?",
        "kpis": "Referral share of new customers, reviews and average rating, NPS, case studies published",
        "tools": "Referral platform, review management, NPS survey tool",
        "low": 0.02, "high": 0.05,
    },
}

DIG, OFF, BOTH = "Digital", "Offline", "Digital and offline"

# (label, channel, group, type, primary stage, other stages, buying model, metric to watch)
PLACEMENTS = [
    # Paid social
    ("Meta · Reels and Stories video", "Meta (Facebook, Instagram)", "Paid social", DIG, "A", "C", "CPM", "Reach, video views"),
    ("Meta · Feed image and carousel", "Meta (Facebook, Instagram)", "Paid social", DIG, "C", "AV", "CPM / CPC", "Click-through rate, landing page views"),
    ("Meta · Lead forms", "Meta (Facebook, Instagram)", "Paid social", DIG, "V", "C", "Cost per lead", "Leads, cost per lead"),
    ("Meta · Catalogue and Advantage+ sales", "Meta (Facebook, Instagram)", "Paid social", DIG, "V", "", "Cost per purchase", "Purchases, ROAS"),
    ("Meta · Retargeting", "Meta (Facebook, Instagram)", "Paid social", DIG, "V", "R", "Cost per purchase", "Conversions, frequency"),
    ("Meta · Click-to-WhatsApp ads", "Meta (Facebook, Instagram)", "Paid social", DIG, "V", "C", "Cost per conversation", "Conversations started"),
    ("Snapchat · Story and Spotlight video", "Snapchat", "Paid social", DIG, "A", "C", "CPM", "Reach, video views"),
    ("Snapchat · Commercials (non-skippable)", "Snapchat", "Paid social", DIG, "A", "", "CPM", "Reach, completed views"),
    ("Snapchat · Lenses and filters", "Snapchat", "Paid social", DIG, "A", "", "Flat fee / CPM", "Plays, shares"),
    ("Snapchat · Collection and dynamic ads", "Snapchat", "Paid social", DIG, "V", "C", "Cost per purchase", "Purchases, ROAS"),
    ("Snapchat · Lead and app install ads", "Snapchat", "Paid social", DIG, "V", "C", "Cost per install / lead", "Installs, leads"),
    ("TikTok · In-feed video", "TikTok", "Paid social", DIG, "A", "C", "CPM", "Reach, video views"),
    ("TikTok · TopView and takeover", "TikTok", "Paid social", DIG, "A", "", "Flat fee / CPM", "Reach, impressions"),
    ("TikTok · Spark Ads (creator posts)", "TikTok", "Paid social", DIG, "C", "A", "CPM / CPV", "Engagement rate, profile visits"),
    ("TikTok · Lead and app install ads", "TikTok", "Paid social", DIG, "V", "C", "Cost per install / lead", "Installs, leads"),
    ("X · Promoted posts and video", "X", "Paid social", DIG, "A", "C", "CPM / CPV", "Impressions, engagements"),
    ("X · Trend takeover", "X", "Paid social", DIG, "A", "", "Flat fee", "Impressions"),
    ("LinkedIn · Sponsored content", "LinkedIn", "Paid social", DIG, "C", "A", "CPC / CPM", "Click-through rate, engaged companies"),
    ("LinkedIn · Thought leader ads", "LinkedIn", "Paid social", DIG, "A", "C", "CPM", "Reach in target accounts"),
    ("LinkedIn · Lead gen forms", "LinkedIn", "Paid social", DIG, "V", "C", "Cost per lead", "Leads, lead quality"),
    ("LinkedIn · Conversation and message ads", "LinkedIn", "Paid social", DIG, "V", "C", "Cost per send", "Open rate, replies"),
    ("LinkedIn · Webinar and event promotion", "LinkedIn", "Paid social", DIG, "C", "", "CPC", "Registrations"),
    # Video and streaming
    ("YouTube · In-stream skippable video", "YouTube", "Online video", DIG, "A", "C", "Cost per view", "Views, view rate"),
    ("YouTube · Bumper 6-second ads", "YouTube", "Online video", DIG, "A", "", "CPM", "Reach, frequency"),
    ("YouTube · Shorts ads", "YouTube", "Online video", DIG, "A", "", "CPM / CPV", "Views"),
    ("YouTube · Demand Gen and video action", "YouTube", "Online video", DIG, "C", "V", "Cost per action", "Conversions, cost per action"),
    ("Streaming · Video ads on streaming platforms", "Streaming and connected TV", "Online video", DIG, "A", "", "CPM", "Reach, completed views"),
    ("Audio · Music streaming and podcast ads", "Digital audio", "Online video", DIG, "A", "", "CPM", "Reach, listens"),
    ("Audio · Podcast sponsorship", "Digital audio", "Online video", DIG, "A", "C", "Flat fee", "Downloads, promo code use"),
    # Search and performance
    ("Google Search · Brand keywords", "Google Ads", "Search and performance", DIG, "V", "", "CPC", "Impression share, conversions"),
    ("Google Search · Non-brand keywords", "Google Ads", "Search and performance", DIG, "V", "C", "CPC", "Conversions, cost per conversion"),
    ("Google · Performance Max", "Google Ads", "Search and performance", DIG, "V", "C", "Cost per conversion", "Conversions, ROAS"),
    ("Google · Shopping ads", "Google Ads", "Search and performance", DIG, "V", "", "CPC", "Purchases, ROAS"),
    ("Google · App campaigns", "Google Ads", "Search and performance", DIG, "V", "C", "Cost per install", "Installs, in-app actions"),
    ("Google · Display remarketing", "Google Ads", "Search and performance", DIG, "V", "R", "CPM / CPC", "Conversions, frequency"),
    ("Apple Search Ads · App Store search", "Apple Search Ads", "Search and performance", DIG, "V", "", "Cost per tap", "Installs, cost per install"),
    ("Marketplaces · Retail media ads", "Marketplaces", "Search and performance", DIG, "V", "C", "CPC", "Sales, advertising cost of sales"),
    ("Affiliates · Commission partners and coupon sites", "Affiliates", "Search and performance", DIG, "V", "", "Cost per sale", "Sales, commission rate"),
    ("In-app · Placements in other apps", "Partner apps", "Search and performance", DIG, "C", "AV", "CPM / flat fee", "Clicks, installs"),
    # Programmatic and display
    ("Programmatic · Display banners", "Programmatic", "Programmatic and display", DIG, "A", "C", "CPM", "Viewable impressions"),
    ("Programmatic · Online video", "Programmatic", "Programmatic and display", DIG, "A", "", "CPM", "Completed views"),
    ("Publishers · Takeovers and sponsorships", "Publisher direct", "Programmatic and display", DIG, "A", "", "Flat fee", "Impressions, clicks"),
    ("Native · Sponsored articles and content recommendation", "Native advertising", "Programmatic and display", DIG, "C", "", "CPC", "Engaged reads"),
    # Influencers and creators
    ("Influencers · Macro and celebrity", "Influencers", "Influencers and creators", DIG, "A", "", "Flat fee", "Reach, views"),
    ("Influencers · Micro and niche creators", "Influencers", "Influencers and creators", DIG, "C", "A", "Flat fee", "Engagement, promo code use"),
    ("Creators · UGC for ad creative", "Creators", "Influencers and creators", DIG, "C", "V", "Per asset", "Creative win rate"),
    # Owned and earned
    ("SEO · Content and technical SEO", "SEO", "Owned and earned", DIG, "C", "V", "Retainer / project", "Organic sessions, rankings"),
    ("AI search · Answer engine visibility", "AI search", "Owned and earned", DIG, "C", "A", "Retainer / project", "Brand mentions in AI answers"),
    ("Content · Blog, guides and reports", "Content marketing", "Owned and earned", DIG, "C", "", "Project", "Engaged reads, sign-ups"),
    ("Content · Webinars and online events", "Content marketing", "Owned and earned", DIG, "C", "V", "Project", "Registrations, attendance"),
    ("Content · Video series and podcast", "Content marketing", "Owned and earned", DIG, "A", "C", "Project", "Views, subscribers"),
    ("Organic social · Always-on publishing", "Organic social", "Owned and earned", DIG, "A", "CR", "Retainer", "Reach, engagement rate"),
    ("Community · WhatsApp, Telegram and Discord groups", "Community", "Owned and earned", DIG, "R", "CD", "Retainer", "Active members"),
    ("Website · Landing pages and conversion testing", "Website", "Owned and earned", DIG, "V", "", "Project", "Conversion rate"),
    ("App stores · App store optimisation", "App stores", "Owned and earned", DIG, "V", "C", "Retainer / project", "Store conversion rate"),
    # CRM and lifecycle
    ("Email · Newsletter", "Email", "CRM and lifecycle", DIG, "R", "C", "Platform fee", "Open rate, clicks"),
    ("Email · Nurture and onboarding flows", "Email", "CRM and lifecycle", DIG, "C", "VR", "Platform fee", "Flow conversion rate"),
    ("WhatsApp · Broadcast and automation", "WhatsApp", "CRM and lifecycle", DIG, "R", "V", "Cost per message", "Read rate, replies"),
    ("SMS · Campaigns and reminders", "SMS", "CRM and lifecycle", DIG, "V", "R", "Cost per message", "Clicks, conversions"),
    ("Push · App and web notifications", "Push notifications", "CRM and lifecycle", DIG, "R", "V", "Platform fee", "Open rate, return visits"),
    ("CRM · Win-back and reactivation", "CRM", "CRM and lifecycle", DIG, "R", "", "Offer cost", "Reactivated customers"),
    ("Meta · Customer list retargeting (existing customers)", "Meta (Facebook, Instagram)", "Paid social", DIG, "R", "V", "CPM / cost per purchase", "Repeat purchases, frequency"),
    ("Google · Customer Match (existing customers)", "Google Ads", "Search and performance", DIG, "R", "V", "CPC / CPM", "Repeat purchases, ROAS"),
    ("Snapchat · Customer list retargeting", "Snapchat", "Paid social", DIG, "R", "V", "CPM", "Repeat purchases, frequency"),
    ("TikTok · Customer list retargeting", "TikTok", "Paid social", DIG, "R", "V", "CPM", "Repeat purchases, frequency"),
    ("App · Re-engagement ads for lapsed users", "App re-engagement", "CRM and lifecycle", DIG, "R", "V", "Cost per re-open or purchase", "Reactivated users, repeat purchases"),
    ("In-app · Messages and personalised offers", "In-app messaging", "CRM and lifecycle", DIG, "R", "V", "Platform fee", "Click rate, repeat purchases"),
    ("Promotions · Promo codes, discounts and bundles", "Promotions", "CRM and lifecycle", BOTH, "V", "R", "Discount cost", "Redemptions, margin after discount"),
    ("Promotions · First-order and welcome discount", "Promotions", "CRM and lifecycle", BOTH, "V", "", "Discount cost", "Redemptions, margin after discount"),
    ("Promotions · Renewal and win-back offer for customers", "Promotions", "CRM and lifecycle", BOTH, "R", "", "Discount cost", "Renewals, margin after discount"),
    ("Loyalty · Points and rewards programme", "Loyalty", "CRM and lifecycle", BOTH, "R", "D", "Programme cost", "Repeat purchase rate"),
    ("Referral · Refer-a-friend programme", "Referral", "CRM and lifecycle", BOTH, "D", "V", "Cost per referral", "Referred customers"),
    ("Reviews · Ratings and review generation", "Reviews", "CRM and lifecycle", DIG, "D", "C", "Platform fee", "Review count, average rating"),
    ("Customer proof · Case studies and testimonials", "Customer proof", "CRM and lifecycle", BOTH, "D", "C", "Project", "Case studies published"),
    ("Ambassadors · Brand ambassador programme", "Ambassadors", "CRM and lifecycle", BOTH, "D", "A", "Programme cost", "Active ambassadors, referrals"),
    # PR
    ("PR · Press office and media relations", "PR", "PR", BOTH, "A", "C", "Retainer", "Coverage, share of voice"),
    ("PR · Thought leadership and bylines", "PR", "PR", BOTH, "A", "C", "Retainer / project", "Published pieces"),
    ("PR · Awards and rankings", "PR", "PR", BOTH, "C", "D", "Entry fees", "Shortlists, wins"),
    # Out of home
    ("OOH · Billboards and road signs", "Out of home", "Out of home", OFF, "A", "", "Flat fee per site", "Estimated reach"),
    ("OOH · Digital screens", "Out of home", "Out of home", OFF, "A", "", "Flat fee / CPM", "Estimated reach"),
    ("OOH · Mall and retail media", "Out of home", "Out of home", OFF, "A", "C", "Flat fee", "Footfall, store visits"),
    ("OOH · Transit (metro, bus, taxi, airport)", "Out of home", "Out of home", OFF, "A", "", "Flat fee", "Estimated reach"),
    ("OOH · Vehicle branding", "Out of home", "Out of home", OFF, "A", "", "Flat fee", "Vehicles branded"),
    # Broadcast and print
    ("TV · Spots and sponsorship", "TV", "Broadcast and print", OFF, "A", "", "Cost per spot", "Reach, rating points"),
    ("Radio · Spots and sponsorship", "Radio", "Broadcast and print", OFF, "A", "", "Cost per spot", "Reach"),
    ("Cinema · On-screen ads", "Cinema", "Broadcast and print", OFF, "A", "", "Flat fee", "Admissions"),
    ("Print · Newspapers and magazines", "Print", "Broadcast and print", OFF, "A", "", "Flat fee", "Circulation"),
    ("Print · Brochures, flyers and catalogues", "Print", "Broadcast and print", OFF, "C", "", "Print cost", "Units distributed"),
    ("Direct mail · Letters and door drops", "Direct mail", "Broadcast and print", OFF, "C", "V", "Cost per piece", "Response rate"),
    # Events and experiential
    ("Events · Trade shows and exhibitions", "Events", "Events and experiential", OFF, "C", "AV", "Stand and build cost", "Leads captured, meetings"),
    ("Events · Own events and launches", "Events", "Events and experiential", OFF, "A", "C", "Event cost", "Attendance, coverage"),
    ("Events · Sponsorships (clubs, venues, conferences)", "Sponsorship", "Events and experiential", OFF, "A", "", "Sponsorship fee", "Reach, brand recall"),
    ("Events · Roadshows, pop-ups and activations", "Events", "Events and experiential", OFF, "A", "C", "Event cost", "Footfall, sign-ups"),
    ("Events · School, campus and community visits", "Events", "Events and experiential", OFF, "C", "A", "Event cost", "Sign-ups"),
    ("Events · Workshops, seminars and demos", "Events", "Events and experiential", OFF, "C", "V", "Event cost", "Attendees, demos booked"),
    ("Events · Customer events and roundtables", "Events", "Events and experiential", OFF, "R", "DC", "Event cost", "Attendance, renewals influenced"),
    # Field, retail and partners
    ("Retail · In-store display and signage", "Retail", "Field, retail and partners", OFF, "V", "A", "Display cost", "Sell-through"),
    ("Retail · Sampling and promoters", "Retail", "Field, retail and partners", OFF, "C", "V", "Cost per day", "Samples given, sales uplift"),
    ("Field sales · Sales collateral and kits", "Field sales", "Field, retail and partners", OFF, "V", "", "Production cost", "Collateral used in deals"),
    ("Field sales · Joint customer visits", "Field sales", "Field, retail and partners", OFF, "V", "C", "Travel cost", "Meetings, opportunities"),
    ("Field sales · Installed demos and samples", "Field sales", "Field, retail and partners", OFF, "V", "C", "Cost per demo", "Demos, win rate"),
    ("Telesales · Outbound calling", "Telesales", "Field, retail and partners", OFF, "V", "", "Cost per call", "Connected calls, conversions"),
    ("Account-based marketing · Target account programmes", "Account-based marketing", "Field, retail and partners", BOTH, "C", "V", "Programme cost", "Engaged accounts, pipeline"),
    ("Partners · Co-marketing campaigns", "Partnerships", "Field, retail and partners", BOTH, "C", "A", "Shared cost", "Partner-sourced leads"),
    ("Partners · Training and enablement", "Partnerships", "Field, retail and partners", OFF, "C", "V", "Training cost", "Partners trained"),
    ("Partners · Reseller incentives", "Partnerships", "Field, retail and partners", OFF, "V", "", "Incentive cost", "Partner-sourced sales"),
    ("Government and institutional relations", "Institutional relations", "Field, retail and partners", OFF, "C", "V", "Programme cost", "Meetings, tenders entered"),
    ("Gifts · Customer gifts and branded merchandise", "Gifts and merchandise", "Field, retail and partners", OFF, "R", "D", "Cost per gift", "Customers reached"),
    ("Customer success · Onboarding programmes", "Customer success", "Field, retail and partners", BOTH, "R", "", "Programme cost", "Activation rate"),
    ("CSR · Community and social impact", "CSR", "Field, retail and partners", OFF, "A", "D", "Programme cost", "Coverage, participation"),
]

# Enablers: (label, category, type, cost model, what to watch)
TOOLS = [
    ("Tools · Web and app analytics", "Analytics"),
    ("Tools · Mobile measurement partner and attribution (e.g. Adjust, AppsFlyer)", "Attribution"),
    ("Tools · Tag management and consent", "Analytics"),
    ("Tools · CRM", "CRM"),
    ("Tools · Marketing automation (email, SMS, WhatsApp, push)", "Marketing automation"),
    ("Tools · Customer engagement platform (e.g. CleverTap, MoEngage, Braze)", "Customer engagement"),
    ("Tools · Customer retargeting and audience sync", "Customer data"),
    ("Tools · Product and in-app analytics (e.g. Mixpanel, Amplitude)", "Analytics"),
    ("Tools · Mobile app marketing and app store optimisation", "Mobile app"),
    ("Tools · Team subscriptions and seats (per user licences)", "Subscriptions"),
    ("Tools · Customer data platform", "Customer data"),
    ("Tools · Dashboards and business intelligence", "Reporting"),
    ("Tools · SEO and AI-visibility tools", "SEO"),
    ("Tools · Social media management and listening", "Social"),
    ("Tools · Design, video and stock libraries", "Creative"),
    ("Tools · AI assistants and generation tools", "AI"),
    ("Tools · Website, hosting and CMS", "Website"),
    ("Tools · Landing page and testing tools", "Website"),
    ("Tools · Survey and research tools", "Research"),
    ("Tools · Call tracking and live chat", "Sales support"),
    ("Tools · Project management and collaboration", "Operations"),
    ("Tools · Ad verification and brand safety", "Media"),
    ("Tools · Influencer and affiliate platforms", "Media"),
    ("Tools · Event and webinar platforms", "Events"),
    ("Tools · Loyalty and referral platforms", "Loyalty"),
    ("Tools · Social platform verification and subscriptions", "Social"),
]
PEOPLE = [
    ("People · In-house team salaries (if held in marketing)", "In-house team"),
    ("People · Training, courses and books", "In-house team"),
    ("People · Freelancers and contractors", "Freelancers"),
    ("People · Recruitment fees", "In-house team"),
    ("Agency · Brand and creative", "Agency"),
    ("Agency · Media buying", "Agency"),
    ("Agency · Performance marketing", "Agency"),
    ("Agency · PR", "Agency"),
    ("Agency · Social media and community", "Agency"),
    ("Agency · SEO and content", "Agency"),
    ("Agency · Events and activation", "Agency"),
    ("Consultant · Strategy or fractional leadership", "Consultant"),
    ("Outsourced · Customer service and moderation", "Outsourced"),
]
CONTENT = [
    ("Production · Brand identity and guidelines", "Brand"),
    ("Production · Photography and studio shoots", "Photo"),
    ("Production · Brand films and ad filming", "Video"),
    ("Production · Short-form social video", "Video"),
    ("Production · Motion graphics and animation", "Video"),
    ("Production · Copywriting and translation (Arabic and English)", "Copy"),
    ("Production · Design for digital and print", "Design"),
    ("Production · Website and app content", "Website"),
    ("Production · Printing and branded merchandise", "Print"),
    ("Production · Music, voice-over and licensing", "Audio"),
    ("Production · Creative variants for testing", "Testing"),
]
RESEARCH = [
    ("Research · Market and customer research", "Research"),
    ("Research · Brand tracking study", "Brand tracking"),
    ("Research · Competitor monitoring", "Competitors"),
    ("Research · Customer satisfaction and NPS", "Customer voice"),
    ("Research · Marketing mix modelling and incrementality tests", "Measurement"),
    ("Research · Usability, concept and focus group testing", "Testing"),
    ("Research · Data and reporting services", "Reporting"),
]
ENABLER_BLOCKS = [
    ("Tools and platforms", "Tools", TOOLS, "Licence / subscription", "Adoption, cost per user"),
    ("People and agencies", "People", PEOPLE, "Salary / retainer", "Delivery against scope"),
    ("Content and production", "Content", CONTENT, "Project", "Assets delivered, reuse rate"),
    ("Research and measurement", "Research", RESEARCH, "Project / subscription", "Decisions informed"),
]

# (name, stage, definition)
KPIS = [
    ("Revenue (net of VAT)", "North star", "Sales after VAT and discounts in the period."),
    ("New customers", "North star", "First-time paying customers in the period."),
    ("Active customers or subscribers", "North star", "Customers with a live contract, subscription or purchase in the period."),
    ("Reach", "Awareness", "Unique people who saw the brand's paid or organic content."),
    ("Share of voice", "Awareness", "Brand's share of category advertising or conversation."),
    ("Aided brand awareness", "Awareness", "Share of the target audience that recognises the brand when prompted (survey)."),
    ("Branded search volume", "Awareness", "Monthly searches for the brand name."),
    ("Video views (completed)", "Awareness", "Views that reached the platform's completion threshold."),
    ("Cost per thousand impressions (CPM)", "Awareness", "Media spend ÷ impressions × 1,000."),
    ("Engaged sessions", "Consideration", "Website or app sessions that lasted, converted or viewed two pages or more."),
    ("Click-through rate", "Consideration", "Clicks ÷ impressions."),
    ("Leads (total)", "Consideration", "First identified actions: registrations, enquiries, trials, demo requests."),
    ("Cost per lead", "Consideration", "Stage 1 media spend ÷ paid leads."),
    ("Qualified leads", "Consideration", "Leads that meet the agreed fit and intent criteria."),
    ("App installs", "Consideration", "First-time installs attributed by the measurement partner."),
    ("Email or WhatsApp sign-ups", "Consideration", "New opted-in contacts."),
    ("Lead to customer rate", "Conversion", "New customers ÷ leads."),
    ("Blended CAC", "Conversion", "Working media spend ÷ new customers. An output, never an input."),
    ("Win rate", "Conversion", "Deals won ÷ deals closed (B2B)."),
    ("Average order value", "Conversion", "Net revenue ÷ orders."),
    ("Revenue from new customers", "Conversion", "Net revenue from first-time customers."),
    ("Return on ad spend (ROAS)", "Conversion", "Attributed revenue ÷ media spend."),
    ("Cart or checkout abandonment rate", "Conversion", "Started checkouts not completed ÷ started checkouts."),
    ("Retention or renewal rate", "Retention", "Customers kept ÷ customers due to renew or active at period start."),
    ("Churn rate", "Retention", "Customers lost ÷ customers at period start."),
    ("Repeat purchase rate", "Retention", "Customers with two or more orders ÷ all customers."),
    ("Customer lifetime value", "Retention", "Gross margin expected from a customer over the relationship."),
    ("Revenue from existing customers", "Retention", "Net revenue from renewals, repeat orders and upsell."),
    ("Monthly active users", "Retention", "Unique users active in the month."),
    ("Net promoter score (NPS)", "Advocacy", "Promoters minus detractors, as a share of respondents."),
    ("Referral share of new customers", "Advocacy", "New customers from referral ÷ all new customers."),
    ("Reviews and average rating", "Advocacy", "Review count and average score on the main platforms."),
    ("Marketing spend as % of revenue", "Efficiency", "Total marketing budget ÷ net revenue."),
    ("LTV to CAC ratio", "Efficiency", "Customer lifetime value ÷ blended CAC."),
    ("CAC payback (months)", "Efficiency", "Blended CAC ÷ monthly gross margin per customer."),
    ("Budget pacing", "Efficiency", "Actual spend to date ÷ planned spend to date."),
]

KPI_STAGES = ["North star", "Awareness", "Consideration", "Conversion", "Retention", "Advocacy", "Efficiency"]
BUSINESS_MODELS = ["B2C subscription or app", "E-commerce", "B2B lead generation", "Marketplace", "Retail and offline", "Services"]
PHASING = ["Follow seasonality", "Even"]
SEASON_METHODS = ["Driver-based", "From history", "Flat"]
SCENARIOS = ["Low", "Base", "High"]
CADENCE = ["Weekly", "Monthly", "Quarterly"]
COMPANY_STAGES = ["Established", "Startup"]
# Startup benchmarks: (business model, what a lead means, lead to customer rate, basis and source).
# A rate of None means no published benchmark was found: the user types their own.
BENCHMARKS = [
    ("B2C subscription or app", "Free trial start", 0.255,
     "RevenueCat, State of Subscription Apps 2026 (115,000+ apps): median trial to paid conversion is 25.5% for trials under 4 days and 42.5% for trials of 17 to 32 days. The lower figure is used. If your lead is a download or registration, expect a much lower rate."),
    ("E-commerce", "Add to cart", 0.298,
     "Baymard Institute: average documented cart abandonment is 70.22% across 50 studies (list updated September 2025), so about 29.8% of carts become orders."),
    ("B2B lead generation", "Qualified enquiry or demo request", None,
     "No published lead to customer benchmark found. Type your own starting rate here or in the CMO Brief."),
    ("Marketplace", "Registration", None,
     "No published lead to customer benchmark found. Type your own starting rate here or in the CMO Brief."),
    ("Retail and offline", "Store visit or enquiry", None,
     "No published lead to customer benchmark found. Type your own starting rate here or in the CMO Brief."),
    ("Services", "Enquiry or booking request", None,
     "No published lead to customer benchmark found. Type your own starting rate here or in the CMO Brief."),
]
# Startup planning rules: (label, value, basis). These are rules for sizing a first budget, not market facts.
STARTUP_RULES = [
    ("Organic share of leads for a startup", 0.0,
     "Planning rule: a new brand has no proven organic demand, so plan as if every lead is paid. Raise it once organic leads show in your data."),
    ("Target CAC as a share of year-one gross margin per customer", 0.33,
     "Planning rule from the widely quoted 3 to 1 ratio of customer value to CAC, usually credited to David Skok. Applied here to year-one gross margin, which is stricter than lifetime value."),
    ("Stage 1 share of target CAC (the rest is conversion cost)", 0.75,
     "Planning split: most of CAC buys the lead, the rest converts it. Change it to fit your sales model."),
]
MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]


def stage_lists():
    """Placements allowed in each funnel block: primary stage first, then other fits."""
    out = {s: [] for s in STAGES}
    for code, stage in STAGE_CODE.items():
        out[stage] += [p[0] for p in PLACEMENTS if p[4] == code]
        out[stage] += [p[0] for p in PLACEMENTS if code in p[5]]
    return out


def channel_groups():
    seen = []
    for p in PLACEMENTS:
        if p[2] not in seen:
            seen.append(p[2])
    return seen
