import * as React from 'react';
import styles from './HowDoI.module.scss';
import type { IHowDoIProps } from './IHowDoIProps';
import { SearchBox } from '@fluentui/react/lib/SearchBox';
import { SPHttpClient } from '@microsoft/sp-http';
import { useEffect, useState } from 'react';

export default function HowDoI(props: IHowDoIProps): React.ReactElement<IHowDoIProps> {
  const [pages, setPages] = useState<any[]>([]);
  const [searchText, setSearchText] = useState('');

  const filteredPages = pages.filter(p =>
    p.Title?.toLowerCase().includes(searchText.toLowerCase())
  );

  useEffect(() => {
    const getPages = async () => {
      try {
        const url = `${props.context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('Site Pages')/items?$select=Title,FileRef,FileLeafRef,Author/Title,Created&$expand=Author&$filter=FileLeafRef ne 'Home.aspx'`;

        const res = await props.context.spHttpClient.get(url, SPHttpClient.configurations.v1);
        const data = await res.json();

        setPages(data.value);
      } catch (error) {
        console.error("Error fetching pages", error);
      }
    };

    void getPages();
  }, []);

  return (
    <section className={styles.howDoI}>
      <div>
        <h2>{props.title}</h2>
        <SearchBox placeholder="Search" onChange={(e, newValue) => setSearchText(newValue || '')} />
        <ul>
          <li className={styles.pageHeader}>
            <strong>Name</strong>
            <strong>Author</strong>
            <strong>Created On</strong>
          </li>
          {filteredPages.map((p, i) => (
            <li key={i}>
              <span>
                <a href={p.FileRef}>{p.Title}</a>
              </span>
              <span>{p.Author?.Title}</span>
              <span>{new Date(p.Created).toLocaleDateString()}</span>
            </li>
          ))}
        </ul>
      </div>
    </section>
  );
}
