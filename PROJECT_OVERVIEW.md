# Project Overview: PPTX Creation & Presentation Server

## 📋 Executive Summary

This project implements a **secure, isolated PowerPoint presentation generation system** with two main components:

1. **PPTX Creation Service** - A Docker-based sandbox for executing JavaScript code to create presentations
2. **Presentation MCP Server** - A Model Context Protocol server that provides AI agents with structured access to presentation creation capabilities

The system demonstrates advanced knowledge in:

- **Containerization & Security** (Docker, VM2 sandboxing)
- **API Design** (REST, MCP protocol)
- **Full-stack Development** (Node.js, Python, Express, Starlette)
- **AI Integration** (MCP protocol for AI agents)
- **Production-ready Architecture** (rate limiting, health checks, error handling)

---

## 🏗️ System Architecture

```
┌─────────────────────────────────────────────────────────────────┐
│                        AI Agent / Client                        │
│                    (Claude, Custom Agents)                      │
└────────────────────────────┬────────────────────────────────────┘
                             │ MCP Protocol (SSE/HTTP)
                             ▼
┌─────────────────────────────────────────────────────────────────┐
│              Presentation MCP Server (Python)                   │
│                  Port: 8001 (Starlette/Uvicorn)                 │
│                                                                 │
│  Tools:                                                         │
│  ├─ get_tutorial()          - Comprehensive guide               │
│  ├─ execute_script()        - Execute JS code                   │
│  └─ download_presentation() - Download PPTX files               │
│                                                                 │
│  Utils:                                                         │
│  └─ PptxApiClient           - HTTP client for PPTX service      │
└────────────────────────────┬────────────────────────────────────┘
                             │ HTTP REST API
                             ▼
┌─────────────────────────────────────────────────────────────────┐
│           PPTX Creation Service (Docker Container)              │
│                  Port: 3000 (Express.js)                        │
│                                                                 │
│  ┌───────────────────────────────────────────────────────────┐  │
│  │              Express.js API Server                        │  │
│  │  - Rate Limiting (100 req/15min)                          │  │
│  │  - Helmet.js Security Headers                             │  │
│  │  - CORS Configuration                                     │  │
│  │  - Request Validation                                     │  │
│  └──────────────────────┬────────────────────────────────────┘  │
│                         │                                       │
│  ┌──────────────────────▼─────────────────────────────────────┐ │
│  │              VM2 Sandbox (Isolated Execution)              │ │
│  │  - 30 second timeout                                       │ │
│  │  - No eval/WebAssembly                                     │ │
│  │  - No file system access                                   │ │
│  │  - No network access (except image URLs)                   │ │
│  │                                                            │ │
│  │  ┌──────────────────────────────────────────────────────┐  │ │
│  │  │         User JavaScript Code                         │  │ │
│  │  │         + pptxgenjs Library                          │  │ │
│  │  │                                                      │  │ │
│  │  │  - Create slides                                     │  │ │
│  │  │  - Add text, images, tables, charts                  │  │ │
│  │  │  - Format and style content                          │  │ │
│  │  └──────────────────────────────────────────────────────┘  │ │
│  └────────────────────────────────────────────────────────────┘ │
│                                                                 │
│  ┌───────────────────────────────────────────────────────────┐  │
│  │              File Management System                       │  │
│  │  - Auto-cleanup (files > 1 hour)                          │  │
│  │  - Directory traversal protection                         │  │
│  │  - Unique filename generation                             │  │
│  └───────────────────────────────────────────────────────────┘  │
└─────────────────────────────────────────────────────────────────┘
```

---

## 🔧 Component 1: PPTX Creation Service

### Technology Stack

- **Runtime**: Node.js
- **Framework**: Express.js
- **Sandbox**: VM2 (isolated JavaScript execution)
- **Library**: pptxgenjs (PowerPoint generation)
- **Container**: Docker with security hardening
- **Security**: Helmet.js, express-rate-limit, CORS

### Key Features

#### 1. Secure Sandbox Execution

```javascript
// server.js - VM2 Sandbox Configuration
const vm = new VM({
  timeout: 30000,        // 30 second execution limit
  sandbox: {
    pres: pres,          // Pre-initialized presentation object
    console: {           // Controlled console access
      log: (...args) => console.log('[SANDBOX]', ...args),
      error: (...args) => console.error('[SANDBOX]', ...args)
    }
  },
  eval: false,           // Disable eval
  wasm: false            // Disable WebAssembly
});
```

**Security Measures:**

- ✅ Isolated Docker container with unprivileged user
- ✅ VM2 sandbox prevents system access
- ✅ No file system operations from user code
- ✅ No network requests (except image URLs)
- ✅ Execution timeout prevents infinite loops
- ✅ Rate limiting prevents abuse

#### 2. REST API Endpoints

**Health Check**

```http
GET /health
Response: { "status": "healthy", "timestamp": "..." }
```

**Execute Script**

```http
POST /api/execute
Content-Type: application/json

{
  "script": "let slide = pres.addSlide(); slide.addText('Hello', {x:1, y:1});",
  "filename": "my_presentation.pptx"
}

Response: {
  "success": true,
  "filename": "my_presentation_1234567890.pptx",
  "size": 12345,
  "downloadUrl": "/api/download/my_presentation_1234567890.pptx"
}
```

**Download File**

```http
GET /api/download/:filename
Response: Binary PPTX file
```

**List Files**

```http
GET /api/files
Response: {
  "count": 2,
  "files": [...]
}
```

#### 3. Automatic File Management

```javascript
// Auto-cleanup old files (>1 hour)
const cleanupOldFiles = () => {
  const now = Date.now();
  const maxAge = 60 * 60 * 1000; // 1 hour
  
  [OUTPUT_DIR, TEMP_DIR].forEach(dir => {
    fs.readdir(dir, (err, files) => {
      files.forEach(file => {
        const filePath = path.join(dir, file);
        fs.stat(filePath, (err, stats) => {
          if (now - stats.mtimeMs > maxAge) {
            fs.unlink(filePath, ...);
          }
        });
      });
    });
  });
};

setInterval(cleanupOldFiles, 30 * 60 * 1000); // Every 30 minutes
```

#### 4. Docker Configuration

```dockerfile
# Dockerfile - Security Hardening
FROM node:18-alpine

# Create non-root user
RUN addgroup -g 1001 -S nodejs && \
    adduser -S nodejs -u 1001

# Install dependencies
WORKDIR /app
COPY package*.json ./
RUN npm ci --only=production

# Copy application
COPY --chown=nodejs:nodejs . .

# Switch to non-root user
USER nodejs

# Expose port
EXPOSE 3000

CMD ["node", "server.js"]
```

```yaml
# docker-compose.yml - Resource Limits
services:
  pptx-sandbox:
    build: .
    ports:
      - "3000:3000"
    deploy:
      resources:
        limits:
          cpus: '1.0'
          memory: 512M
    security_opt:
      - no-new-privileges:true
```

### Code Examples

**Simple Presentation Script**

```javascript
// User script executed in sandbox
pres.layout = 'LAYOUT_16x9';
pres.title = 'My Presentation';

let slide = pres.addSlide();
slide.addText('Hello World!', {
  x: 1,
  y: 2,
  fontSize: 48,
  bold: true,
  color: '363636'
});
```

**Advanced Presentation with Chart**

```javascript
pres.layout = 'LAYOUT_16x9';

// Title slide
let titleSlide = pres.addSlide();
titleSlide.background = { color: '2C3E50' };
titleSlide.addText('Quarterly Report', {
  x: 0.5, y: 2.5, w: 9, h: 1.5,
  fontSize: 44, bold: true, color: 'FFFFFF', align: 'center'
});

// Chart slide
let chartSlide = pres.addSlide();
chartSlide.addChart(pres.ChartType.bar, [
  {
    name: 'Sales',
    labels: ['Q1', 'Q2', 'Q3', 'Q4'],
    values: [100, 120, 140, 160]
  }
], {
  x: 1, y: 1.5, w: 8, h: 3.5
});
```

---

## 🔧 Component 2: Presentation MCP Server

### Technology Stack

- **Language**: Python 3.7+
- **Framework**: Starlette (ASGI)
- **Server**: Uvicorn
- **Protocol**: MCP (Model Context Protocol)
- **Transport**: SSE (Server-Sent Events) + HTTP
- **Client**: Custom HTTP client for PPTX service

### Key Features

#### 1. MCP Protocol Implementation

```python
# presentation_mcp_server.py - MCP Server Setup
from mcp.server import Server
from mcp.types import TextContent, Tool
from mcp.server.sse import SseServerTransport

mcp_server = Server("presentation-creator")

@mcp_server.list_tools()
async def list_tools() -> list[Tool]:
    """Expose tools to AI agents"""
    return [
        Tool(
            name="get_tutorial",
            description="Get comprehensive guide for creating presentations",
            inputSchema={"type": "object", "properties": {}}
        ),
        Tool(
            name="execute_script",
            description="Execute JavaScript to create PPTX",
            inputSchema={
                "type": "object",
                "properties": {
                    "script": {"type": "string", "minLength": 1},
                    "filename": {"type": "string"}
                },
                "required": ["script"]
            }
        ),
        Tool(
            name="download_presentation",
            description="Download created PPTX file",
            inputSchema={
                "type": "object",
                "properties": {
                    "filename": {"type": "string", "pattern": "^.*\\.pptx$"}
                },
                "required": ["filename"]
            }
        )
    ]
```

#### 2. Tool Execution Handler

```python
@mcp_server.call_tool()
async def call_tool(name: str, arguments: Any) -> list[TextContent]:
    """Handle tool calls from AI agents"""
    try:
        if name == "get_tutorial":
            result = get_tutorial()
            return format_response(result)
  
        elif name == "execute_script":
            script = arguments.get("script")
            filename = arguments.get("filename")
            result = execute_script(script, filename)
            return format_response(result)
  
        elif name == "download_presentation":
            filename = arguments.get("filename")
            result = download_presentation(filename)
            return format_response(result)
  
    except Exception as e:
        logger.error(f"Error executing tool {name}: {str(e)}", exc_info=True)
        return [TextContent(
            type="text",
            text=f"❌ Error: {str(e)}\n\nPlease check the server logs."
        )]
```

#### 3. HTTP API Client

```python
# utils/pptx_api_client.py - API Client Implementation
class PptxApiClient:
    """Client for interacting with PPTX Docker service"""
  
    def __init__(self, base_url: str = "http://localhost:3000"):
        self.base_url = base_url.rstrip('/')
        self.api_url = f"{self.base_url}/api"
  
    def execute_script(self, script: str, filename: Optional[str] = None) -> Dict[str, Any]:
        """Execute JavaScript script via API"""
        payload = {"script": script, "filename": filename}
  
        response = requests.post(
            f"{self.api_url}/execute",
            json=payload,
            headers={"Content-Type": "application/json"},
            timeout=35
        )
  
        result = response.json()
  
        if response.status_code == 200 and result.get('success'):
            return {
                "success": True,
                "filename": result.get('filename'),
                "size": result.get('size'),
                "download_url": f"{self.base_url}{result.get('downloadUrl')}",
                "message": result.get('message')
            }
        else:
            return {
                "success": False,
                "error": result.get('error', 'Unknown error'),
                "error_type": result.get('type', 'Error')
            }
```

#### 4. Execute Script Tool

```python
# tools/execute_script.py - Script Execution Tool
def execute_script(script: str, filename: Optional[str] = None) -> dict:
    """Execute JavaScript code to create PPTX presentation"""
  
    # Validate inputs
    if not script or not isinstance(script, str):
        raise ValueError("Script must be a non-empty string")
  
    if len(script) > 10 * 1024 * 1024:  # 10 MB limit
        raise ValueError(f"Script too large: {len(script)} bytes")
  
    # Get API URL from environment
    api_url = os.getenv('PPTX_API_URL', 'http://localhost:3000')
    client = PptxApiClient(base_url=api_url)
  
    # Check service health
    health = client.check_health()
    if not health.get('success'):
        return {
            "success": False,
            "error": "PPTX service is not available",
            "hint": "Run: cd pptx_creation && docker-compose up -d"
        }
  
    # Execute script
    result = client.execute_script(script, filename)
  
    if result.get('success'):
        return {
            "success": True,
            "message": "Presentation created successfully",
            "filename": result.get('filename'),
            "size_human": f"{result.get('size', 0) / 1024:.2f} KB",
            "download_url": result.get('download_url'),
            "next_step": f"Use download_presentation tool with filename: {result.get('filename')}"
        }
    else:
        return {
            "success": False,
            "error": result.get('error'),
            "hints": [
                "Check JavaScript syntax",
                "Ensure you're not using forbidden operations",
                "Verify you're not creating new pres object",
                "Review the tutorial with get_tutorial tool"
            ]
        }
```

#### 5. SSE Transport Setup

```python
# Starlette application with SSE support
from starlette.applications import Starlette
from starlette.routing import Route, Mount

sse = SseServerTransport("/messages/")

async def handle_sse(request):
    """Handle SSE connections from MCP clients"""
    async with sse.connect_sse(request.scope, request.receive, request._send) as streams:
        await mcp_server.run(
            streams[0],
            streams[1],
            mcp_server.create_initialization_options()
        )
    return Response()

app = Starlette(
    debug=True,
    routes=[
        Route("/", endpoint=handle_root),
        Route("/sse", endpoint=handle_sse, methods=["GET"]),
        Mount("/messages/", app=sse.handle_post_message),
    ],
)
```

### Integration with AI Agents

**Claude Desktop Configuration**

```json
{
  "mcpServers": {
    "presentation": {
      "command": "python3",
      "args": ["/path/to/presentation_server/presentation_mcp_server.py"],
      "env": {
        "PPTX_API_URL": "http://localhost:3000"
      }
    }
  }
}
```

**Custom MCP Client Usage**

```python
from mcp import ClientSession
from mcp.client.sse import sse_client

async with sse_client("http://localhost:8001/sse") as (read, write):
    async with ClientSession(read, write) as session:
        await session.initialize()
  
        # Get tutorial
        tutorial = await session.call_tool("get_tutorial", {})
  
        # Execute script
        result = await session.call_tool("execute_script", {
            "script": "let slide = pres.addSlide(); slide.addText('AI Generated', {x:1, y:1});"
        })
```

---

## 🔒 Security Architecture

### Multi-Layer Security Approach

#### Layer 1: Container Isolation

- Docker container with minimal Alpine Linux base
- Non-root user execution (UID 1001)
- Resource limits (CPU, memory)
- No new privileges flag
- Read-only file system (except output directories)

#### Layer 2: VM2 Sandbox

- Isolated JavaScript execution context
- No access to Node.js modules (require/import disabled)
- No eval or WebAssembly
- 30-second execution timeout
- Controlled console access only

#### Layer 3: API Security

- Rate limiting: 100 requests per 15 minutes per IP
- Helmet.js security headers
- CORS configuration
- Request size limits (10 MB)
- Input validation and sanitization
- Directory traversal protection

#### Layer 4: File System Security

- Automatic cleanup of old files (>1 hour)
- Unique filename generation with timestamps
- Path validation to prevent traversal attacks
- Separate output and temp directories

### Security Code Examples

**Rate Limiting**

```javascript
const limiter = rateLimit({
  windowMs: 15 * 60 * 1000,  // 15 minutes
  max: 100,                   // 100 requests per window
  message: 'Too many requests from this IP'
});
app.use('/api/', limiter);
```

**Filename Validation**

```javascript
// Prevent directory traversal
if (filename.includes('..') || filename.includes('/') || filename.includes('\\')) {
  return res.status(400).json({ error: 'Invalid filename' });
}
```

**Unique Filename Generation**

```javascript
const timestamp = Date.now();
const hash = crypto.randomBytes(8).toString('hex');
const outputFilename = `${path.parse(filename).name}_${timestamp}.pptx`;
```

---

## 📊 Technical Complexity Highlights

### 1. **Asynchronous Architecture**

- Express.js async/await patterns
- Python asyncio for MCP server
- SSE for real-time communication
- Non-blocking I/O operations

### 2. **Protocol Implementation**

- Full MCP (Model Context Protocol) server implementation
- SSE transport layer
- Tool schema definitions with JSON Schema
- Structured error handling and response formatting

### 3. **Sandboxing & Isolation**

- VM2 sandbox configuration
- Docker containerization
- Resource limitation
- Security context management

### 4. **API Design**

- RESTful endpoints with proper HTTP methods
- Comprehensive error responses
- Health check patterns
- File streaming and downloads

### 5. **Error Handling**

```python
# Comprehensive error handling with helpful hints
def execute_script(script: str, filename: Optional[str] = None) -> dict:
    try:
        # Validation
        if len(script) > 10 * 1024 * 1024:
            raise ValueError(f"Script too large")
  
        # Health check
        if not client.check_health().get('success'):
            return {
                "success": False,
                "error": "Service unavailable",
                "hint": "Run: docker-compose up -d"
            }
  
        # Execute
        result = client.execute_script(script, filename)
  
        if result.get('success'):
            return {
                "success": True,
                "next_step": "Use download_presentation tool"
            }
        else:
            return {
                "success": False,
                "hints": [
                    "Check JavaScript syntax",
                    "Review tutorial",
                    "Verify execution time < 30s"
                ]
            }
    except Exception as e:
        logger.error(f"Error: {e}", exc_info=True)
        return {"success": False, "error": str(e)}
```

### 6. **Logging & Monitoring**

```python
# Structured logging
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s [%(levelname)s] %(message)s',
    handlers=[
        logging.FileHandler('/tmp/presentation_mcp_server.log'),
        logging.StreamHandler(sys.stderr)
    ]
)
```

---

## 🎯 Use Cases

### 1. AI-Powered Presentation Generation

AI agents can create presentations based on natural language requests:

```
User: "Create a quarterly sales report presentation"
AI Agent: 
  1. Calls get_tutorial() to understand capabilities
  2. Generates JavaScript code for presentation
  3. Calls execute_script() with generated code
  4. Calls download_presentation() to retrieve file
```

### 2. Automated Report Generation

```python
# Python automation script
import requests

data = fetch_quarterly_data()
script = generate_presentation_script(data)

response = requests.post('http://localhost:3000/api/execute', json={
    'script': script,
    'filename': 'quarterly_report.pptx'
})

if response.json()['success']:
    download_presentation(response.json()['filename'])
```

### 3. Batch Presentation Creation

```python
# Create multiple presentations
presentations = [
    {"title": "Sales Report", "data": sales_data},
    {"title": "Marketing Report", "data": marketing_data},
    {"title": "Finance Report", "data": finance_data}
]

for pres_config in presentations:
    script = generate_script(pres_config)
    create_presentation(script, f"{pres_config['title']}.pptx")
```

---

## 📈 Performance & Scalability

### Resource Management

- **CPU Limit**: 1.0 cores per container
- **Memory Limit**: 512 MB per container
- **Execution Timeout**: 30 seconds per script
- **File Cleanup**: Automatic cleanup every 30 minutes
- **Rate Limiting**: 100 requests per 15 minutes per IP

### Scalability Options

```yaml
# Horizontal scaling with Docker Compose
services:
  pptx-sandbox-1:
    build: .
    ports: ["3001:3000"]
  
  pptx-sandbox-2:
    build: .
    ports: ["3002:3000"]
  
  pptx-sandbox-3:
    build: .
    ports: ["3003:3000"]
  
  nginx:
    image: nginx
    ports: ["80:80"]
    # Load balancer configuration
```

---

## 🧪 Testing & Quality Assurance

### Test Coverage

**Unit Tests**

```python
# test_server.py - MCP Server Tests
def test_execute_script_success():
    script = "let slide = pres.addSlide(); slide.addText('Test', {x:1, y:1});"
    result = execute_script(script)
    assert result['success'] == True
    assert 'filename' in result

def test_execute_script_validation():
    result = execute_script("")  # Empty script
    assert result['success'] == False
    assert 'error' in result
```

**Integration Tests**

```python
# example_usage.py - Full workflow tests
def test_full_workflow():
    # 1. Check health
    assert check_health() == True
  
    # 2. Create presentation
    result = create_presentation(EXAMPLE_SIMPLE)
    assert result['success'] == True
  
    # 3. Download file
    assert download_file(result['filename']) == True
  
    # 4. Verify file exists
    assert os.path.exists(f"downloads/{result['filename']}")
```

---

## 📚 Documentation Quality

### Comprehensive Documentation

- **README.md**: Full user guide with examples
- **AGENT_INSTRUCTIONS.md**: Detailed guide for AI agents
- **QUICKSTART.md**: Quick setup guide
- **API Documentation**: Complete endpoint reference
- **Code Comments**: Inline documentation
- **Type Hints**: Python type annotations

### Example Documentation Snippet

```python
def execute_script(script: str, filename: Optional[str] = None) -> Dict[str, Any]:
    """
    Execute JavaScript code to create a PPTX presentation.
  
    Args:
        script: JavaScript code using pptxgenjs library. The 'pres' object
                is already available - do NOT create it. Example:
                "let slide = pres.addSlide(); slide.addText('Hello', {x:1, y:1});"
        filename: Optional filename for the presentation (without timestamp suffix).
                  If not provided, a random filename will be generated.
  
    Returns:
        dict: Execution result containing:
            - success (bool): Whether execution succeeded
            - filename (str): Generated filename with timestamp
            - size (int): File size in bytes
            - download_url (str): URL to download the file
            - error (str): Error message if failed
  
    Raises:
        ValueError: If script is empty or too large (>10 MB)
  
    Example:
        >>> result = execute_script("let slide = pres.addSlide();")
        >>> print(result['filename'])
        'presentation_1234567890.pptx'
    """
```

---

## 🚀 Deployment

### Quick Start

```bash
# 1. Start PPTX service
cd pptx_creation
docker-compose up -d

# 2. Start MCP server
cd ../presentation_server
pip install -r requirements.txt
python3 presentation_mcp_server.py

# 3. Test the system
curl http://localhost:3000/health
curl http://localhost:8001/
```

### Production Deployment

```bash
# Build optimized Docker image
docker build -t pptx-sandbox:prod --target production .

# Run with production settings
docker run -d \
  --name pptx-sandbox \
  --restart unless-stopped \
  -p 3000:3000 \
  --memory="512m" \
  --cpus="1.0" \
  --security-opt no-new-privileges:true \
  pptx-sandbox:prod
```

---

## 📊 Project Statistics

- **Total Lines of Code**: ~2,500+ lines
- **Languages**: JavaScript (Node.js), Python
- **Frameworks**: Express.js, Starlette, Uvicorn
- **Protocols**: HTTP/REST, MCP, SSE
- **Security Layers**: 4 (Container, Sandbox, API, File System)
- **API Endpoints**: 7 (PPTX service) + 3 (MCP tools)
- **Documentation Files**: 5 (README, AGENT_INSTRUCTIONS, QUICKSTART, etc.)
- **Test Files**: 3 (example_usage.py, test_server.py, test_simple.js)

---

## 🎯 Conclusion

This project demonstrates **production-ready, enterprise-grade software engineering** with:

1. **Security-First Design**: Multi-layer security with Docker isolation, VM2 sandboxing, and comprehensive input validation
2. **Modern Architecture**: Microservices pattern with clear separation of concerns
3. **AI Integration**: Full MCP protocol implementation for seamless AI agent integration
4. **Code Quality**: Clean, well-documented, type-safe code with comprehensive error handling
5. **DevOps Excellence**: Containerization, resource management, health checks, and monitoring
6. **Scalability**: Designed for horizontal scaling and high availability

The system successfully bridges the gap between AI agents and PowerPoint generation, providing a **secure, reliable, and user-friendly** interface for programmatic presentation creation.

---

## 📸 Example Screenshots

Below are examples of the system in action:

### Example 1: Generated Presentation Output 1

![Generated Presentation Output 1](image1.png)

### Example 2: Generated Presentation Output 2

![Generated Presentation Output 2](image2.png)

### Example 3: Client view

![Client view](image3.png)
---
