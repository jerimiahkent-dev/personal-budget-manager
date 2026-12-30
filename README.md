# Personal Budget Manager

A local-first personal finance application designed around the envelope budgeting methodology, without requiring cloud services or bank account integrations. The current MVP is implemented using Excel and VBA.

## Motivation

Actively manage money throughout its lifecycle: incoming funds, funds at rest, and outgoing payments.

- Enhance financial visibility through summarized views of available funds and spending.
- Establish fund allocations for recurring payments, anticipated expenses, and savings goals.
- Reduce "black hole" spending by categorizing everyday expenditures.
- Support informed and deliberate decisions about how available money is utilized.
- Facilitate meaningful budget-related conversations and collaborative financial decision-making.

## Budget Lifecycle

Fund → Spend → Close → Discuss → Decide → Execute → Evaluate

## Core Concepts

### Allocations

Borrowing from the envelope budgeting methodology, known obligations, anticipated expenses, and savings goals are represented as allocations. Each allocation can be assigned a funding amount per cycle, an account where its funds reside between spending events, a funding source, and a funding priority.

Allocations represent the intended purpose of funds independently of their physical location.

### Physical Accounts

Physical accounts represent the actual financial accounts where funds reside, spending occurs, or payments are directed. These may include checking accounts, savings accounts, and credit card accounts.

Money can also be transferred to external accounts that are not tracked within the budget.

### Funding Periods

The purpose of a funding period is to distribute incoming funds according to established allocations and manage the subsequent use of those funds.

A funding period is not constrained to a fixed length of time. Instead, the beginning of each period is explicitly established, allowing the application to support biweekly, semimonthly, monthly, or other funding schedules.

Multiple funding events may occur within a single funding period.

### Period Closeout

The application uses **General Spending** as the initial destination for remaining unallocated funds because everyday household spending can be difficult to predict and constrain to specific allocations.

At the end of the funding period, any remaining General Spending funds are swept into the **Emergency** allocation for subsequent review and potential redistribution during the decision phase.

A funding period cannot be closed while any allocation has a negative balance.

### Reconciliation

Reconciliation ensures that the funds physically held in each account align with the funds represented by the allocations assigned to that account.

Differences between actual and expected account balances are identified to determine what physical transfers may be required.

### Deliberate Financial Decisions

Although funds are initially distributed according to established allocations, certain events require discussion and deliberate decision-making.

Examples include:

-   Resolving overspent allocations by redistributing available funds.
-   Determining how surplus General Spending funds should be utilized.
-   Redirecting funds in response to changing household priorities.
-   Evaluating whether existing allocations are consistently overfunded or underfunded.

The application is intended to facilitate these conversations and decisions rather than make them on behalf of the household.
## Current implementation
## Getting started
## Repository structure
## Road map
## License