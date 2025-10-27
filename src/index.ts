// Copyright (c) Microsoft Corporation. All rights reserved.
// Licensed under the MIT License.

// Import required packages
import * as path from 'path';
import * as restify from 'restify';
import dotenv from 'dotenv';
dotenv.config();

// Import required bot services.
// See https://aka.ms/bot-services to learn more about the different parts of a bot.
import { ConfigurationServiceClientCredentialFactory, MemoryStorage, TurnContext } from 'botbuilder';

import {
    ActionPlanner,
    AI,
    Application,
    OpenAIModel,
    PromptManager,
    TeamsAdapter,
    TurnState
} from '@microsoft/teams-ai';

import { OllamaModel } from './OllamaModel';
import { MistralModel } from './MistralModel';

import { addResponseFormatter } from './responseFormatter';
import { VectraDataSource } from './VectraDataSource';

const missingCredentialKeys = ['MicrosoftAppId', 'MicrosoftAppPassword'].filter((key) => !process.env[key]);
if (missingCredentialKeys.length > 0) {
    throw new Error(`Missing required environment variables: ${missingCredentialKeys.join(', ')}`);
}

const botType = process.env.BOT_TYPE || 'MultiTenant';

// Create adapter.
// See https://aka.ms/about-bot-adapter to learn more about how bots work.
const adapter = new TeamsAdapter(
    {},
    new ConfigurationServiceClientCredentialFactory({
        MicrosoftAppType: botType,
        MicrosoftAppId: process.env.MicrosoftAppId,
        MicrosoftAppPassword: process.env.MicrosoftAppPassword,
        MicrosoftAppTenantId: process.env.MicrosoftAppTenantId
    })
);

// Catch-all for errors.
const onTurnErrorHandler = async (context: TurnContext, error: any) => {
    // This check writes out errors to console log .vs. app insights.
    // NOTE: In production environment, you should consider logging this to Azure
    //       application insights.
    console.error(`\n [onTurnError] unhandled error: ${error}`);
    console.log(error);

    // Send a trace activity, which will be displayed in Bot Framework Emulator
    await context.sendTraceActivity(
        'OnTurnError Trace',
        `${error}`,
        'https://www.botframework.com/schemas/error',
        'TurnError'
    );

    // Send a message to the user
    await context.sendActivity('The bot encountered an error or bug.');
    await context.sendActivity('To continue to run this bot, please fix the bot source code.');
};

// Set the onTurnError for the singleton CloudAdapter.
adapter.onTurnError = onTurnErrorHandler;

// Create HTTP server.
const server = restify.createServer();
server.use(restify.plugins.bodyParser());

server.listen(process.env.port || process.env.PORT || 3978, () => {
    console.log(`\n${server.name} listening to ${server.url}`);
    console.log('\nGet Bot Framework Emulator: https://aka.ms/botframework-emulator');
    console.log('\nTo test your bot in Teams, sideload the app manifest.json within Teams Apps.');
    console.log(`\nAdapter configured for BOT_TYPE '${botType}'.`);
});

// eslint-disable-next-line @typescript-eslint/no-empty-interface
interface ConversationState {}
type ApplicationTurnState = TurnState<ConversationState>;

if (!process.env.OPENAI_KEY && !process.env.AZURE_OPENAI_KEY) {
    if (!process.env.OLLAMA_ENDPOINT && !process.env.MISTRAL_API_URL) {
        throw new Error(
            'Missing environment variables - please check that OPENAI_KEY, AZURE_OPENAI_KEY, OLLAMA_ENDPOINT, or MISTRAL_API_URL is set.'
        );
    }
}

// Create AI components
let model;
if (process.env.MISTRAL_API_URL && process.env.MISTRAL_API_TOKEN) {
    model = new MistralModel({
        endpoint: process.env.MISTRAL_API_URL,
        model: process.env.MISTRAL_MODEL || 'mistral-small-latest',
        token: process.env.MISTRAL_API_TOKEN
    });
} else if (process.env.OLLAMA_ENDPOINT) {
    model = new OllamaModel({
        endpoint: process.env.OLLAMA_ENDPOINT,
        model: process.env.OLLAMA_MODEL || 'llama3.2'
    });
} else {
    model = new OpenAIModel({
        // OpenAI Support
        apiKey: process.env.OPENAI_KEY!,
        defaultModel: 'gpt-4o',
        project: process.env.OPENAI_PROJECT_KEY!,
        clientOptions: { apiKey: process.env.OPENAI_KEY! },

        // Azure OpenAI Support
        azureApiKey: process.env.AZURE_OPENAI_KEY!,
        azureDefaultDeployment: 'gpt-3.5-turbo',
        azureEndpoint: process.env.AZURE_OPENAI_ENDPOINT!,
        azureApiVersion: '2023-03-15-preview',

        // Request logging
        logRequests: true
    });
}

const prompts = new PromptManager({
    promptsFolder: path.join(__dirname, '../src/prompts')
});

const planner = new ActionPlanner({
    model,
    prompts,
    defaultPrompt: 'default'
});

// Define storage and application
const storage = new MemoryStorage();
const app = new Application<ApplicationTurnState>({
    storage,
    ai: {
        planner
    }
});

// Register your data source with planner
planner.prompts.addDataSource(
    new VectraDataSource({
        name: 'teams-ai',
        apiKey: process.env.OPENAI_KEY!,
        azureApiKey: process.env.AZURE_OPENAI_KEY!,
        azureEndpoint: process.env.AZURE_OPENAI_ENDPOINT!,
        indexFolder: path.join(__dirname, '../index')
    })
);

// Add a custom response formatter to convert markdown code blocks to <pre> tags
addResponseFormatter(app);

// Register other AI actions
app.ai.action(
    AI.FlaggedInputActionName,
    async (context: TurnContext, state: ApplicationTurnState, data: Record<string, any>) => {
        await context.sendActivity(`I'm sorry your message was flagged: ${JSON.stringify(data)}`);
        return AI.StopCommandName;
    }
);

app.ai.action(AI.FlaggedOutputActionName, async (context: TurnContext, state: ApplicationTurnState, data: any) => {
    await context.sendActivity(`I'm not allowed to talk about such things.`);
    return AI.StopCommandName;
});

// Default message handler: reply to all messages
app.message(/.*/, async (context, state) => {
    console.log('[Bot] Message handler triggered');
    await context.sendActivity({ type: 'typing' });
    const result = await planner.completePrompt(context, state, 'default');
    console.log('[Bot] planner.completePrompt result:', result);
    if (result && result.status === 'success') {
        if (typeof result === 'string') {
            await context.sendActivity(result);
        } else if ('output' in result) {
            await context.sendActivity((result as any).output);
        } else {
            await context.sendActivity(JSON.stringify(result));
        }
    } else {
        await context.sendActivity('Sorry, I did not get a response from the AI.');
    }
    console.log('[Bot] AI reply sent');
});

// Listen for incoming server requests.
server.post('/api/messages', async (req, res) => {
    // Route received a request to adapter for processing
    await adapter.process(req, res as any, async (context) => {
        // Dispatch to application for routing
        await app.run(context);
    });
});
