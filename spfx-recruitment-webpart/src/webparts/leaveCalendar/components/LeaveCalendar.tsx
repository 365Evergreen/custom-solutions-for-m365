import * as React from 'react';
import styles from './LeaveCalendar.module.scss';
import { Calendar, dateFnsLocalizer, Views } from 'react-big-calendar';
import 'react-big-calendar/lib/css/react-big-calendar.css';
import { format, parse, startOfWeek, getDay } from 'date-fns';
import { enUS } from 'date-fns/locale';
import type { ILeaveCalendarProps } from './ILeaveCalendarProps';


const locales = {
  'en-US': enUS,
};
const localizer = dateFnsLocalizer({
  format,
  parse,
  startOfWeek: () => startOfWeek(new Date(), { weekStartsOn: 1 }),
  getDay,
  locales,
});

export default class LeaveCalendar extends React.Component<ILeaveCalendarProps> {
  render(): React.ReactNode {
    const { events, view } = this.props;
    return (
      <section className={styles.leaveCalendar}>
        <Calendar
          localizer={localizer}
          events={events}
          startAccessor="start"
          endAccessor="end"
          titleAccessor="title"
          views={[Views.MONTH, Views.WEEK]}
          defaultView={view}
          style={{ height: 600 }}
        />
      </section>
    );
  }
}
