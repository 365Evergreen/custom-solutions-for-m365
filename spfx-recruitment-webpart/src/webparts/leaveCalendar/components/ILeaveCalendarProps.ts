

export interface ILeaveCalendarResource {
  typeOfLeave?: string;
  status?: string;
}

export interface ILeaveCalendarEvent {
  title: string;
  start: Date;
  end: Date;
  allDay?: boolean;
  resource?: ILeaveCalendarResource;
}

export interface ILeaveCalendarProps {
  events: ILeaveCalendarEvent[];
  view: 'month' | 'week';
}
