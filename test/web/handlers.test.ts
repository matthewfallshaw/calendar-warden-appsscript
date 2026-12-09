import { describe, it, expect, vi, beforeEach } from 'vitest';
import {
  doGet,
  responseInvalidParams,
  responseEventNotFound,
  responseError,
  responseSuccess,
} from '../../src/web/handlers';
import type { Request, EventWithCalendarId, Report } from '../../src/types';
import { createMockCapabilities } from '../helpers/mock-capabilities';

// HtmlService is not available under test
vi.mock('../../src/notifications/service', () => ({
  addNotification: vi.fn(),
  reportError: vi.fn(),
}));
import { reportError } from '../../src/notifications/service';
vi.mock('../../src/web/templates', () => ({
  standardTemplate: vi.fn(),
  responseStandard: vi.fn(),
}));

vi.mock('../../src/utils/formatting', () => ({
  jsonOut: vi.fn(),
}));

import { standardTemplate, responseStandard } from '../../src/web/templates';
import { jsonOut } from '../../src/utils/formatting';

describe('web handlers', () => {
  let mockRequest: Request;
  let mockEvent: EventWithCalendarId;
  let mockReport: Report;
  let mockHtmlOutput: GoogleAppsScript.HTML.HtmlOutput;
  let caps: ReturnType<typeof createMockCapabilities>;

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

    caps = createMockCapabilities();

    // Reset all mocks
    vi.clearAllMocks();

    // Setup default mock implementations
    caps.calendar.get = vi.fn(() => mockEvent);
    vi.mocked(standardTemplate).mockImplementation(
      () => ({ status: '', message: '', detail: '' }) as any
    );
    vi.mocked(responseStandard).mockReturnValue(mockHtmlOutput);
    vi.mocked(jsonOut).mockReturnValue('{"mocked": "json"}');
  });

  describe('doGet', () => {
    /** The template doGet rendered (standardTemplate is mocked to return a plain object). */
    function rendered(): { status: string; message: string } {
      return vi.mocked(responseStandard).mock.calls.at(-1)![0] as unknown as {
        status: string;
        message: string;
      };
    }

    it('applies the action and reports success', () => {
      doGet(mockRequest, caps);

      expect(caps.calendar.get).toHaveBeenCalledWith('test-calendar@example.com', 'test-event-id');
      expect(caps.calendar.patch).toHaveBeenCalledTimes(1);
      expect(caps.calendar.patch.mock.calls[0][1].transparency).toBe('transparent');
      expect(rendered().status).toBe('success');
      expect(rendered().message).toContain('made <em>Free</em>');
    });

    it.each([
      ['makefree', 'transparent'],
      ['makebusy', 'opaque'],
      ['MAKEFREE', 'transparent'],
    ])('accepts action=%s case-insensitively (old emails link in lower case)', (action, want) => {
      mockEvent.transparency = want === 'opaque' ? 'transparent' : 'opaque';
      mockRequest.parameter.action = action;

      doGet(mockRequest, caps);

      expect(caps.calendar.patch.mock.calls[0][1].transparency).toBe(want);
      expect(rendered().status).toBe('success');
    });

    it('reports missing parameters without touching the calendar', () => {
      mockRequest.parameter.eventId = '';

      doGet(mockRequest, caps);

      expect(caps.calendar.get).not.toHaveBeenCalled();
      expect(rendered().status).toBe('error');
    });

    it('reports an event it cannot find', () => {
      caps.calendar.get = vi.fn(() => null);

      doGet(mockRequest, caps);

      expect(rendered().message).toContain('Event not found');
    });

    it('reports an action that cannot run from a link, without patching', () => {
      mockRequest.parameter.action = 'notify';

      doGet(mockRequest, caps);

      expect(caps.calendar.patch).not.toHaveBeenCalled();
      expect(rendered().status).toBe('error');
      expect(rendered().message).toContain('notify');
    });

    it('reports a failed patch as an error', () => {
      caps.calendar.patch = vi.fn(() => {
        throw new Error('Calendar said no');
      });

      doGet(mockRequest, caps);

      expect(rendered().status).toBe('error');
      expect(rendered().message).toContain('Calendar said no');
      expect(reportError).toHaveBeenCalledWith(
        `url-action-makeFree-${mockRequest.parameter.calendarId}-${mockRequest.parameter.eventId}`,
        expect.any(String),
        new Error('Calendar said no')
      );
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
