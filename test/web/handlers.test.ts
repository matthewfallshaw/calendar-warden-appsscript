import { describe, it, expect, vi, beforeEach } from 'vitest';
import {
  doGet,
  responseInvalidParams,
  responseEventNotFound,
  responseError,
  responseSuccess,
} from '../../src/web/handlers';
import type { Request, EventWithCalendarId, Report, RequestParameters } from '../../src/types';

// Mock dependencies
vi.mock('../../src/utils/validation', () => ({
  validParams: vi.fn(),
}));

vi.mock('../../src/calendar/events', () => ({
  getCalendarEvent: vi.fn(),
}));

vi.mock('../../src/rules/actions', () => ({
  makeEventBe: vi.fn(),
}));

vi.mock('../../src/web/templates', () => ({
  standardTemplate: vi.fn(),
  responseStandard: vi.fn(),
}));

vi.mock('../../src/utils/formatting', () => ({
  jsonOut: vi.fn(),
}));

vi.mock('../../src/actions/utils', () => ({
  createSimpleAction: vi.fn(),
  applyAction: vi.fn(),
}));

// Validation is now done directly with ActionSchema.safeParse

import { validParams } from '../../src/utils/validation';
import { getCalendarEvent } from '../../src/calendar/events';
import { makeEventBe } from '../../src/rules/actions';
import { standardTemplate, responseStandard } from '../../src/web/templates';
import { jsonOut } from '../../src/utils/formatting';
import { createSimpleAction, applyAction } from '../../src/actions/utils';
import { ActionSchema } from '../../src/actions/registry';

describe('web handlers', () => {
  let mockRequest: Request;
  let mockEvent: EventWithCalendarId;
  let mockReport: Report;
  let mockHtmlOutput: GoogleAppsScript.HTML.HtmlOutput;

  beforeEach(() => {
    mockRequest = {
      parameter: {
        calendarId: 'test-calendar@example.com',
        eventId: 'test-event-id',
        action: 'makeFree',
      },
      queryString: 'calendarId=test-calendar@example.com&eventId=test-event-id&action=makeFree',
      contextPath: '',
      contentLength: 0,
    };

    mockEvent = {
      id: 'test-event-id',
      calendarId: 'test-calendar@example.com',
      summary: 'Test Event',
      htmlLink: 'https://calendar.google.com/event/test-event-id',
      transparency: 'opaque',
    };

    mockReport = {
      event: mockEvent,
      message: 'made <em>free</em>',
    };

    mockHtmlOutput = {
      getContent: () => '<html>Mock Content</html>',
      setXFrameOptionsMode: vi.fn(),
    } as any;

    // Reset all mocks
    vi.clearAllMocks();

    // Setup default mock implementations
    vi.mocked(validParams).mockReturnValue(true);
    vi.mocked(getCalendarEvent).mockReturnValue(mockEvent);
    vi.mocked(makeEventBe).mockReturnValue(mockReport);
    vi.mocked(standardTemplate).mockReturnValue({
      status: '',
      message: '',
      detail: '',
    });
    vi.mocked(responseStandard).mockReturnValue(mockHtmlOutput);
    vi.mocked(jsonOut).mockReturnValue('{"mocked": "json"}');
    
    // ActionSchema.safeParse runs directly, no mocking needed
    vi.mocked(createSimpleAction).mockReturnValue({
      type: 'makeFree',
      transform: vi.fn((event) => ({ ...event, transparency: 'transparent' })),
      eventLogTemplate: vi.fn(() => 'made free'),
    });
    vi.mocked(applyAction).mockReturnValue({
      event: { ...mockEvent, transparency: 'transparent' },
    });
  });

  describe('doGet', () => {
    it('should successfully process valid request', () => {
      const result = doGet(mockRequest);

      expect(validParams).toHaveBeenCalledWith(mockRequest.parameter);
      expect(getCalendarEvent).toHaveBeenCalledWith('test-calendar@example.com', 'test-event-id');
      expect(createSimpleAction).toHaveBeenCalledWith('makeFree');
      expect(applyAction).toHaveBeenCalled();
      expect(makeEventBe).not.toHaveBeenCalled(); // Should use new system
      expect(Logger.log).toHaveBeenCalledWith('doGet: processing makeFree for event test-event-id');
      expect(result).toBe(mockHtmlOutput);
    });

    it('should return invalid params response for invalid parameters', () => {
      vi.mocked(validParams).mockReturnValue(false);

      const result = doGet(mockRequest);

      expect(validParams).toHaveBeenCalledWith(mockRequest.parameter);
      expect(getCalendarEvent).not.toHaveBeenCalled();
      expect(makeEventBe).not.toHaveBeenCalled();
      expect(result).toBe(mockHtmlOutput);
    });

    it('should return event not found response when event is null', () => {
      vi.mocked(getCalendarEvent).mockReturnValue(null);

      const result = doGet(mockRequest);

      expect(getCalendarEvent).toHaveBeenCalledWith('test-calendar@example.com', 'test-event-id');
      expect(makeEventBe).not.toHaveBeenCalled();
      expect(result).toBe(mockHtmlOutput);
    });

    it('should handle errors in action processing', () => {
      const error = new Error('Action failed');
      vi.mocked(applyAction).mockImplementation(() => {
        throw error;
      });

      const result = doGet(mockRequest);

      expect(applyAction).toHaveBeenCalled();
      expect(result).toBe(mockHtmlOutput);
    });

    it('should handle different action types', () => {
      mockRequest.parameter.action = 'makeBusy';

      doGet(mockRequest);

      expect(createSimpleAction).toHaveBeenCalledWith('makeBusy');
      expect(applyAction).toHaveBeenCalled();
      expect(makeEventBe).not.toHaveBeenCalled();
      expect(Logger.log).toHaveBeenCalledWith('doGet: processing makeBusy for event test-event-id');
    });

    it('should fallback to old system for non-registry actions', () => {
      mockRequest.parameter.action = 'unknownAction';

      doGet(mockRequest);

      expect(createSimpleAction).not.toHaveBeenCalled();
      expect(applyAction).not.toHaveBeenCalled();
      expect(makeEventBe).toHaveBeenCalledWith('unknownAction', mockEvent);
    });
  });

  describe('responseInvalidParams', () => {
    it('should generate error response for missing calendarId', () => {
      const requestMissingCalendarId: Request = {
        ...mockRequest,
        parameter: {
          calendarId: '',
          eventId: 'test-event-id',
          action: 'makeFree',
        },
      };

      responseInvalidParams(requestMissingCalendarId);

      expect(standardTemplate).toHaveBeenCalled();
      expect(responseStandard).toHaveBeenCalledWith(
        expect.objectContaining({
          status: 'error',
          message: expect.stringContaining('Missing calendarId'),
        })
      );
    });

    it('should generate error response for missing eventId', () => {
      const requestMissingEventId: Request = {
        ...mockRequest,
        parameter: {
          calendarId: 'test-calendar@example.com',
          eventId: '',
          action: 'makeFree',
        },
      };

      responseInvalidParams(requestMissingEventId);

      expect(responseStandard).toHaveBeenCalledWith(
        expect.objectContaining({
          status: 'error',
          message: expect.stringContaining('Missing eventId'),
        })
      );
    });

    it('should generate error response for missing action', () => {
      const requestMissingAction: Request = {
        ...mockRequest,
        parameter: {
          calendarId: 'test-calendar@example.com',
          eventId: 'test-event-id',
          action: '',
        },
      };

      responseInvalidParams(requestMissingAction);

      expect(responseStandard).toHaveBeenCalledWith(
        expect.objectContaining({
          status: 'error',
          message: expect.stringContaining('Missing action'),
        })
      );
    });

    it('should generate error response for multiple missing params', () => {
      const requestMissingMultiple: Request = {
        ...mockRequest,
        parameter: {
          calendarId: '',
          eventId: '',
          action: 'makeFree',
        },
      };

      responseInvalidParams(requestMissingMultiple);

      expect(responseStandard).toHaveBeenCalledWith(
        expect.objectContaining({
          status: 'error',
          message: expect.stringMatching(/Missing calendarId.*Missing eventId/s),
        })
      );
    });
  });

  describe('responseEventNotFound', () => {
    it('should generate event not found response', () => {
      responseEventNotFound(mockRequest);

      expect(standardTemplate).toHaveBeenCalled();
      expect(responseStandard).toHaveBeenCalledWith(
        expect.objectContaining({
          status: 'error',
          message: '<p>Event not found.</p>\n',
        })
      );
      expect(jsonOut).toHaveBeenCalledWith(mockRequest);
    });
  });

  describe('responseError', () => {
    it('should handle Error objects', () => {
      const error = new Error('Test error message');

      responseError(mockRequest, mockEvent, error);

      expect(responseStandard).toHaveBeenCalledWith(
        expect.objectContaining({
          status: 'error',
          message: '<p>Error: Test error message</p>\n',
        })
      );
    });

    it('should handle non-Error objects', () => {
      const errorObj = { code: 'UNKNOWN', message: 'Something went wrong' };

      responseError(mockRequest, mockEvent, errorObj);

      expect(responseStandard).toHaveBeenCalledWith(
        expect.objectContaining({
          status: 'error',
          message: expect.stringContaining('Unknown error occurred'),
        })
      );
    });

    it('should include request, event, and error in detail', () => {
      const error = new Error('Test error');

      responseError(mockRequest, mockEvent, error);

      expect(jsonOut).toHaveBeenCalledWith({
        request: mockRequest,
        event: mockEvent,
        error,
      });
    });
  });

  describe('responseSuccess', () => {
    it('should generate success response with event link', () => {
      responseSuccess(mockReport);

      expect(responseStandard).toHaveBeenCalledWith(
        expect.objectContaining({
          status: 'success',
          message: expect.stringMatching(
            new RegExp(`${mockEvent.htmlLink}.*${mockReport.message}`, 's')
          ),
        })
      );
    });

    it('should include event in detail', () => {
      responseSuccess(mockReport);

      expect(jsonOut).toHaveBeenCalledWith(mockEvent);
    });

    it('should handle events without HTML links', () => {
      const reportWithoutLink: Report = {
        event: { ...mockEvent, htmlLink: undefined },
        message: 'updated successfully',
      };

      responseSuccess(reportWithoutLink);

      expect(responseStandard).toHaveBeenCalledWith(
        expect.objectContaining({
          status: 'success',
          message: expect.stringContaining('updated successfully'),
        })
      );
    });
  });
});