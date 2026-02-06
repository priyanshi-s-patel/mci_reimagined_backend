# MCI Reimagined Backend

> Contract Intelligence Backend - ASP.NET Core 10.0 Web API

## Overview

This is the backend API for the Contract Intelligence system. Currently implemented with Node.js/Express for the hackathon prototype, with plans to migrate to ASP.NET Core 10.0 for production.

## Current Stack (Hackathon Prototype)

| Technology | Purpose |
|------------|---------|
| Node.js | Runtime |
| Express | Web Framework |
| TypeScript | Type Safety |
| Drizzle ORM | Database Access |
| PostgreSQL | Database |

## Target Stack (Production)

| Technology | Purpose |
|------------|---------|
| ASP.NET Core 10.0 | Web API Framework |
| C# | Programming Language |
| Entity Framework Core | ORM |
| Azure SQL Managed Instance | Database |
| Azure Blob Storage | Document Storage |
| Azure AI Services | Document Processing |

## Getting Started

```bash
# Install dependencies
npm install

# Set up environment variables
cp .env.example .env

# Run database migrations
npm run db:migrate

# Start development server
npm run dev
```

## Project Structure

```
├── index.ts              # Application entry point
├── routes.ts             # API route definitions
├── db.ts                 # Database configuration
├── storage.ts            # Storage abstraction
├── azure-storage.ts      # Azure Blob Storage integration
├── content-understanding.ts  # AI document processing
├── excel-export.ts       # Excel export functionality
├── formatted-exports.ts  # Report generation
└── shared/               # Shared types and schemas
```

## API Documentation

API documentation is available at `/api/docs` when running the server.

## Architecture

Following Clean Architecture principles:

```
┌─────────────────────────────────────────────┐
│         Presentation Layer (API)            │
└──────────────────┬──────────────────────────┘
                   │
┌──────────────────▼──────────────────────────┐
│       Application Layer (Use Cases)         │
└──────────────────┬──────────────────────────┘
                   │
┌──────────────────▼──────────────────────────┐
│          Domain Layer (Core)                │
└──────────────────┬──────────────────────────┘
                   │
┌──────────────────▼──────────────────────────┐
│       Infrastructure Layer (Details)        │
└─────────────────────────────────────────────┘
```

## License

Proprietary - MRI Software
